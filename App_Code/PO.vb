Imports Microsoft.VisualBasic
Public Class POClass
    Private CommonFxn As CommonLayer.Common
    Private FrontObject As BuyerEaseBH.FrontCommon
    Public DicCapFxn As DictionaryCaption
    Private ds As DataSet
    Public intDtFormat As Integer
    Private strQry As String
    Private _notApplicableTna As Boolean

    Public Sub New(ByVal objCommon As CommonLayer.Common)
        CommonFxn = objCommon
        DicCapFxn = New DictionaryCaption(CommonFxn)
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn, DicCapFxn)
        DicCapFxn.LoadDictionaryCaption("51")
        intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

    End Sub


    Public Function GetPOTypeDescr(ByVal str0POTypes As String, Optional ByVal str0POTypeID As String = "") As String
        Dim strValue As String

        If Trim(str0POTypes) = "" Then
            str0POTypes = IIf(Val(str0POTypeID) > 50, "900012", "900011")
        End If

        strValue = ""
        If Trim(str0POTypeID) <> "" And Val(str0POTypeID) > 10 Then
            strValue = FrontObject.RetrieveInfo("OptionTable", "OptionID = '" & Trim(str0POTypes) & Format(Val(str0POTypeID), "000") & "'", "OptionName")
        End If
        If Trim(strValue) = "" Then
            strValue = CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(str0POTypes) = 900012, "76~31~01", "76~21~01"))
        End If
        Return strValue
    End Function

#Region " PO Deletion "
    Public Function RemovePO(ByVal strPOID As String) As String
        Dim intCanDelete As Int16
        intCanDelete = 0
        strQry = " Select Count(*) From POItemDtl " & _
            " Inner Join POItemHdr on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            " Where ( ISNULL(POItemHdr.ShippedQty,0) + ISNULL(POItemHdr.QCQty,0) + ISNULL(POItemDtl.QCQty,0) > 0 " & _
            "           Or POItemDtl.pRowID in " & _
            "                 ( Select POTnA.POItemDtlRowID From POTnA " & _
            "                       Where POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            " 		                    And ( (POTnA.ActualDt is not null And POTnA.NotRqd=1) " & _
            "		                          Or ( ISNULL((Select Count(*) from Comment " & _
            "                                       Where Comment.ContextType = '41' And Comment.ContextID = POTnA.pRowID),0) > 0" & _
            "                                    ) " & _
            "                               ) " & _
            "                 ) " & _
            "   ) " & _
            " And POItemHdr.POID = '" & strPOID & "' "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows(0).Item(0) > 0 Then Return "The work has already started! Cannot delete purchase order(s)"

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        If intCanDelete >= 0 Then
            intCanDelete = IIf(CommonFxn.CheckForeignKey("POHdr", "", strPOID), -1, 0)
        End If

        If CommonFxn.GetOption("301023000") AndAlso intCanDelete >= 0 Then
            strQry = "Select pRowID From POHdr Where advPayment_Adjustment_POID = '" & strPOID & "'"
            ds = CommonFxn.GetData(strQry)
            If Not ds Is Nothing AndAlso ds.Tables(0).Rows.Count > 0 Then
                For i = 0 To ds.Tables(0).Rows.Count - 1
                    strQry = "Update POHdr Set advPayment_Status = 1, advPayment_Adjustment_POID = NULL Where pRowID = '" & Trim(ds.Tables(0).Rows(i).Item("pRowID")) & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQry)
                Next
            End If
        End If

        '---------------------- POItemDtlSizeDtl -----------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemDtlSizeDtl Where POItemDtlSizeDtl.POItemDtlID " & _
                "   in (Select POItemDtl.pRowID From POItemDtl " & _
                "           Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                "                       And POItemHdr.POID = '" & strPOID & "' " & _
                "           Where POItemDtl.pRowID = POItemDtlSizeDtl.POItemDtlID ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of POItemDtlSizeDtl ", "Purchase Order")
        End If

        ' ----- Added by Mohit on 28 Aug 2015 ----------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete TnAPendingTempRemarks Where TnAPendingTempID in (select pRowID from TnAAlertTempDtl where TnAID in (Select pRowID From POTnA Where POItemDtlRowID " & _
                "   in (Select POItemDtl.pRowID From POItemDtl " & _
                "           Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                "                       And POItemHdr.POID = '" & strPOID & "' " & _
                "           Where POItemDtl.pRowID = POTnA.POItemDtlRowID ))) "

            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of TnAPendingTempRemarks ", "Purchase Order")
        End If

        If intCanDelete >= 0 Then
            strQry = "Delete TnAAlertTempDtl Where TnaID in ( Select pRowID From POTnA Where POTnA.POItemDtlRowID " & _
                "   in (Select POItemDtl.pRowID From POItemDtl " & _
                "           Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                "                       And POItemHdr.POID = '" & strPOID & "' " & _
                "           Where POItemDtl.pRowID = POTnA.POItemDtlRowID )) "

            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of TnAAlertTempDtl ", "Purchase Order")
        End If
        ' ----------------------------------------------------------------------

        '---------------------- POTnA -----------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From POTnA Where POTnA.POItemDtlRowID " & _
                "   in (Select POItemDtl.pRowID From POItemDtl " & _
                "           Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                "                       And POItemHdr.POID = '" & strPOID & "' " & _
                "           Where POItemDtl.pRowID = POTnA.POItemDtlRowID ) "

            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of TNA ", "Purchase Order")
        End If

        '--------------- PO Item Dtl ----------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemDtl Where POItemDtl.POItemHdrID " & _
                "   in (Select POItemHdr.pRowID From POItemHdr " & _
                "           Where POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                "               And POItemHdr.POID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of POItemDtl ", "Purchase Order")
        End If

        '---------------------- POItemHdr Prododuct Specification ------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrProdSpecs Where POItemHdrProdSpecs.POItemHdrID " & _
                "   in (Select POItemHdr.pRowID From POItemHdr " & _
                "           Where POItemHdr.pRowID = POItemHdrProdSpecs.POItemHdrID " & _
                "               And POItemHdr.POID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of POItemHdrProdSpecs ", "Purchase Order")
        End If

        '---------------------- POItemHdrShipToSizeDtl -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrShipToSizeDtl Where POItemHdrShipToSizeDtl.POItemHdrID " & _
                "   in (Select POItemHdr.pRowID From POItemHdr " & _
                "           Where POItemHdr.pRowID = POItemHdrShipToSizeDtl.POItemHdrID " & _
                "               And POItemHdr.POID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of POItemHdrShipToSizeDtl ", "Purchase Order")
        End If

        '---------------------- POItemHdrSizeDtl -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrSizeDtl Where POItemHdrSizeDtl.POItemHdrID " & _
                "   in (Select POItemHdr.pRowID From POItemHdr " & _
                "           Where POItemHdr.pRowID = POItemHdrSizeDtl.POItemHdrID " & _
                "               And POItemHdr.POID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of POItemHdrSizeDtl ", "Purchase Order")
        End If

        '---------------------- POItemHdrShipToDtl -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrShipToDtl Where POItemHdrShipToDtl.POItemHdrID " & _
                "   in (Select POItemHdr.pRowID From POItemHdr " & _
                "           Where POItemHdr.pRowID = POItemHdrShipToDtl.POItemHdrID " & _
                "               And POItemHdr.POID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of POItemHdrShipToDtl ", "Purchase Order")
        End If

        '---------- Insoection Instructions -----------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrCritical Where POItemHdrCritical.POItemHdrID " & _
               "   in (Select POItemHdr.pRowID From POItemHdr " & _
               "           Where POItemHdr.pRowID = POItemHdrCritical.POItemHdrID " & _
               "               And POItemHdr.POID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        '---------- Product Specification -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrProdSpecs Where POItemHdrProdSpecs.POItemHdrID " & _
               "   in (Select POItemHdr.pRowID From POItemHdr " & _
               "           Where POItemHdr.pRowID = POItemHdrProdSpecs.POItemHdrID " & _
               "               And POItemHdr.POID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        '---------------------- PO Item Hdr Delivery Extn --------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrDeliveryExtension where POItemHdrID " & _
                "   in (Select POItemHdr.pRowID From POItemHdr " & _
                "           Where POItemHdr.pRowID = POItemHdrDeliveryExtension.POItemHdrID " & _
                "               And POItemHdr.POID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of POItemHdrDeliveryExtension ", "Purchase Order")
        End If

        '---------------------- POItemHdr ModLog -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete ModLog Where Convert(int,ModLog.ContextType) > 30 And ContextTable = 'POItemHdr'" & _
                " And ModLog.ContextID " & _
                "   in (Select POItemHdr.pRowID From POItemHdr " & _
                "           Where POItemHdr.pRowID = ModLog.ContextID " & _
                "               And POItemHdr.POID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of ModLog ", "Purchase Order")
        End If

        '------------ PO Item Hdr Comments Attention ------------
        If intCanDelete >= 0 Then
            strQry = "Delete CommentAttention where CommentAttention.CommentID " & _
            " in (Select Comment.pRowID From Comment " & _
            "           Inner Join POItemHdr on POItemHdr.pRowID = Comment.ContextID " & _
            "           Where Comment.pRowID = CommentAttention.CommentID " & _
            "               And Comment.ContextType = '52' And POItemHdr.POID = '" & strPOID & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of CommentAttention ", "Purchase Order")
        End If

        '------------ PO Item Hdr Comments Log ------------------
        If intCanDelete >= 0 Then
            strQry = "Delete CommentLog where CommentLog.CommentHdrID " & _
            " in (Select Comment.pRowID From Comment " & _
            "           Inner Join POItemHdr on POItemHdr.pRowID = Comment.ContextID " & _
            "           Where Comment.pRowID = CommentLog.CommentHdrID " & _
            "               And Comment.ContextType = '52' And POItemHdr.POID = '" & strPOID & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of CommentLog ", "Purchase Order")
        End If

        '---------------------- PO Item Hdr Comments ------------
        If intCanDelete >= 0 Then
            strQry = "Delete Comment where ContextType = '52' " & _
                "    And Comment.ContextID " & _
                "   in (Select POItemHdr.pRowID From POItemHdr " & _
                "           Where POItemHdr.pRowID = Comment.ContextID " & _
                "               And POItemHdr.POID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of Comment ", "Purchase Order")
        End If

        '---------------------- PO Item Hdr Enclosures ----------
        If intCanDelete >= 0 Then
            strQry = "Delete Enclosures where ContextType = '52' And ContextID " & _
                "   in (Select POItemHdr.pRowID From POItemHdr " & _
                "           Where POItemHdr.pRowID = Enclosures.ContextID " & _
                "               And POItemHdr.POID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of Enclosures ", "Purchase Order")
        End If


        '---------------------- PO Hdr ModLog -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete ModLog Where Convert(int,ModLog.ContextType) <= 30 And ContextTable = 'POHdr' " & _
                " And ModLog.ContextID = '" & strPOID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of ModLog for POhdr ", "Purchase Order")
        End If

        '------------ PO Hdr Comments Attention ------------
        If intCanDelete >= 0 Then
            strQry = "Delete CommentAttention where CommentAttention.CommentID " & _
            " in (Select Comment.pRowID From Comment " & _
            "           Where Comment.pRowID = CommentAttention.CommentID " & _
            "               And Comment.ContextType = '51' And Comment.ContextID = '" & strPOID & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of CommentAttention for POhdr ", "Purchase Order")
        End If

        '------------ PO Hdr Comments Log ------------------
        If intCanDelete >= 0 Then
            strQry = "Delete CommentLog where CommentLog.CommentHdrID " & _
            " in (Select Comment.pRowID From Comment " & _
            "           Where Comment.pRowID = CommentLog.CommentHdrID " & _
            "               And Comment.ContextType = '51' And Comment.ContextID = '" & strPOID & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of CommentLog for POhdr ", "Purchase Order")
        End If

        '---------------------- PO Hdr Comments ------------
        If intCanDelete >= 0 Then
            strQry = "Delete Comment where ContextType = '51' And ContextID = '" & strPOID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of Comment for POhdr ", "Purchase Order")
        End If

        '---------------------- PO Hdr Enclosures ----------
        If intCanDelete >= 0 Then
            strQry = "Delete Enclosures where ContextType = '51' And ContextID = '" & strPOID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of Enclosures for POhdr ", "Purchase Order")
        End If

        '---------------------- PO Color Code -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete AssoColor Where AssoType='21' " & _
                " And AssoID = '" & strPOID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of AssoColor for POhdr ", "Purchase Order")
        End If

        '--------------- PO Item Hdr ------------------
        If intCanDelete >= 0 Then
            strQry = "delete From POItemHdr where POID = '" & strPOID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of POItemHdr", "Purchase Order")
        End If
        ' ---------- POHdr ----------------------------
        If intCanDelete >= 0 Then
            strQry = "delete from  POHdr where pRowID = '" & strPOID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of POhdr", "Purchase Order")
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Item"
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function RemoveSetItem(ByVal strPOItemHdrRowID As String) As String
        Dim intCanDelete As Int16
        intCanDelete = 0

        '------ Check PO Item Status -----------------------------------
        strQry = " Select Count(*) From POItemHdr " & _
            " Where ShippedQty = 0 AND Status < 40 And pRowID = '" & strPOItemHdrRowID & "' "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return "The work has already started! Cannot delete item(s)"
        '---------------------------------------------------------------

        '------ Check if Shipped or Work Started -----------------------
        strQry = " Select Count(*) From POItemDtl " & _
            " Inner Join POItemHdr on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            " Where ( ISNULL(POItemHdr.ShippedQty,0) + ISNULL(POItemHdr.QCQty,0) + ISNULL(POItemDtl.QCQty,0) > 0 " & _
            "           Or POItemDtl.pRowID in " & _
            "                 ( Select POTnA.POItemDtlRowID From POTnA " & _
            "                       Where POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            " 		                    And ( (POTnA.ActualDt is not null And POTnA.NotRqd=1) " & _
            "		                          Or ( ISNULL((Select Count(*) from Comment " & _
            "                                       Where Comment.ContextType = '41' And Comment.ContextID = POTnA.pRowID),0) > 0" & _
            "                                    ) " & _
            "                               ) " & _
            "                 ) " & _
            "   ) " & _
            " And POItemHdr.pRowID = '" & strPOItemHdrRowID & "' "

        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows(0).Item(0) > 0 Then Return "The work has already started! Cannot delete item(s)"
        '---------------------------------------------------------------

        intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")

        ' ----- Added by Mohit on 28 Aug 2015 ----------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete TnAPendingTempRemarks Where TnAPendingTempID in (select pRowID from TnAAlertTempDtl where TnAID in (Select pRowID From POTnA Where POItemDtlRowID " & _
                " in (Select POItemDtl.pRowID From POItemDtl Where POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " And POItemDtl.POItemHdrID = '" & strPOItemHdrRowID & "')))"

            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of TnAPendingTempRemarks", "Purchase Order Item")
        End If

        If intCanDelete >= 0 Then
            strQry = "Delete TnAAlertTempDtl Where TnaID in ( Select pRowID From POTnA Where POTnA.POItemDtlRowID " & _
               " in (Select POItemDtl.pRowID From POItemDtl Where POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " And POItemDtl.POItemHdrID = '" & strPOItemHdrRowID & "'))"

            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of TnAAlertTempDtl", "Purchase Order Item")
        End If
        ' ----------------------------------------------------------------------

        '---------------------- POItemDtlSizeDtl -----------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemDtlSizeDtl Where POItemDtlSizeDtl.POItemDtlID in " & _
                " (Select POItemDtl.pRowID From POItemDtl Where POItemDtl.pRowID = POItemDtlSizeDtl.POItemDtlID " & _
                " And POItemDtl.POItemHdrID = '" & strPOItemHdrRowID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of Size", "Purchase Order Set Item")
        End If
        '---------------------- POTnA -----------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POTna Where POTnA.POItemDtlRowID in " & _
                " (Select POItemDtl.pRowID From POItemDtl Where POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " And POItemDtl.POItemHdrID = '" & strPOItemHdrRowID & "')"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of TNA", "Purchase Order Set Item")
        End If

        '---------------------- POItemHdrShipToSizeDtl -------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrShipToSizeDtl Where POItemHdrID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of POItemHdrShipToSizeDtl", "Purchase Order Set Item")
        End If

        '---------------------- POItemHdr Product Specification ----
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrProdSpecs WHERE POItemHdrID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of Item Extension", "Purchase Order Set Item")
        End If

        '---------------------- POItemHdrSizeDtl -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrSizeDtl Where POItemHdrID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of POItemHdrSizeDtl", "Purchase Order Set Item")
        End If

        '---------------------- POItemHdrShipToDtl -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrShipToDtl Where POItemHdrID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of POItemHdrShipToDtl", "Purchase Order Set Item")
        End If

        '---------------------- POItemDtl -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemDtl Where POItemHdrID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of POItemDtl", "Purchase Order Set Item")
        End If

        '---------- Insoection Instructions -----------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrCritical Where POItemHdrID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        '---------- Product Specification -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrProdSpecs Where POItemHdrID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        '---------------------- PO Item Hdr Delivery Extn --------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdrDeliveryExtension where POItemHdrID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of Item Extension", "Purchase Order Set Item")
        End If

        '---------------------- PO Item Hdr ModLog -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete ModLog Where Convert(int,ModLog.ContextType) > 30 And ContextTable = 'POItemHdr' " & _
                " And ModLog.ContextID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of ModLog", "Purchase Order Set Item")
        End If

        '------------ PO Item Hdr Comments Attention ------------
        If intCanDelete >= 0 Then
            strQry = "Delete CommentAttention where CommentAttention.CommentID " & _
            " in (Select Comment.pRowID From Comment " & _
            "           Where Comment.pRowID = CommentAttention.CommentID " & _
            "               And Comment.ContextType = '52' And Comment.ContextID = '" & strPOItemHdrRowID & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of CommentAttention", "Purchase Order Set Item")
        End If

        '------------ PO Item Hdr Comments Log ------------------
        If intCanDelete >= 0 Then
            strQry = "Delete CommentLog where CommentLog.CommentHdrID " & _
            " in (Select Comment.pRowID From Comment " & _
            "           Where Comment.pRowID = CommentLog.CommentHdrID " & _
            "               And Comment.ContextType = '52' And Comment.ContextID = '" & strPOItemHdrRowID & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of CommentLog", "Purchase Order Set Item")
        End If

        '---------------------- PO Item Hdr Comments ------------
        If intCanDelete >= 0 Then
            strQry = "Delete Comment where ContextType = '52' " & _
            "    And ContextID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of Comment", "Purchase Order Set Item")
        End If

        '---------------------- PO Item Hdr Enclosures ----------
        If intCanDelete >= 0 Then
            strQry = "Delete Enclosures where ContextType = '52' " & _
            "    And ContextID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of Enclosures", "Purchase Order Set Item")
        End If

        '---------------------- POItemHdr -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemHdr Where pRowID = '" & strPOItemHdrRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemHdrRowID, "Deletion  of POItemHdr", "Purchase Order Set Item")
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Item"
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function RemoveItem(ByVal strPOItemDtlRowID As String) As Boolean
        Dim intCanDelete As Int16
        intCanDelete = 0

        strQry = " Select Count(*) From POItemDtl " & _
            " Where ( POItemDtl.QCQty > 0 Or POItemDtl.pRowID " & _
            "           in (Select POTnA.POItemDtlRowID From POTnA " & _
            "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            " 		                    And ( (POTnA.ActualDt is not null And POTnA.NotRqd=1) " & _
            "		                            Or ( ISNULL((Select Count(*) from Comment " & _
            "                                   Where Comment.ContextType = '41' And Comment.ContextID = POTnA.pRowID),0) > 0) ) ) ) " & _
            " And POItemDtl.pRowID = '" & strPOItemDtlRowID & "'"
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows(0).Item(0) > 0 Then Return False

        '---------------------- POItemDtlSizeDtl -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemDtlSizeDtl Where POItemDtlID = '" & strPOItemDtlRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemDtlRowID, "Deletion  of Size", "Purchase Order Item")
        End If

        ' ----- Added by Mohit on 28 Aug 2015 ----------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete TnAPendingTempRemarks Where TnAPendingTempID in (select pRowID from TnAAlertTempDtl where TnAID in (Select pRowID From POTnA Where POItemDtlRowID " & _
                " in (Select POItemDtl.pRowID From POItemDtl Where POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " And POItemDtl.POItemHdrID = '" & strPOItemDtlRowID & "')))"

            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemDtlRowID, "Deletion  of TNA", "Purchase Order Item")
        End If

        If intCanDelete >= 0 Then
            strQry = "Delete TnAAlertTempDtl Where TnaID in ( Select pRowID From POTnA Where POTnA.POItemDtlRowID " & _
               " in (Select POItemDtl.pRowID From POItemDtl Where POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " And POItemDtl.POItemHdrID = '" & strPOItemDtlRowID & "'))"

            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemDtlRowID, "Deletion  of TNA", "Purchase Order Item")
        End If
        ' ----------------------------------------------------------------------

        '---------------------- POTnA ----------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POTna Where POTnA.POItemDtlRowID in " & _
                " (Select POItemDtl.pRowID From POItemDtl Where POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " And POItemDtl.POItemHdrID = '" & strPOItemDtlRowID & "')"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemDtlRowID, "Deletion  of TNA", "Purchase Order Item")
        End If

        '---------------------- POItemDtl -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete POItemDtl Where pRowID = '" & strPOItemDtlRowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOItemDtlRowID, "Deletion  of Item", "Purchase Order Item")
        End If

        Return intCanDelete >= 0
    End Function
#End Region

#Region " PO Item Visibility "
    Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
        If Val(CommonFxn.GetValidationValue(10)) < 1 Then Return -1

        Dim strQuery As String

        ' --- Update Query-------------------------------------------
        strQuery = " Update POItemHdr set HotStatus = " & Val(intHotStatus) & " " & _
               " Where pRowID = '" & Trim(strPOItemHdrID) & "' "
        If CommonFxn.ExecuteQuery(strQuery) < 0 Then Return -1
        '-------------------------------------------------------------------------
        Return 1
    End Function
    Public Function GetPOItemVisibilityIcon(ByVal intHotStatus As Int16, Optional ByVal iRule As Integer = -1) As String
        Dim sVal As String
        If iRule < 0 Then iRule = Val(CommonFxn.GetValidationValue(10))
        Select Case iRule
            Case 1              '' Star
                sVal = IIf(intHotStatus > 0, "starred", "starred_grey") & ".gif"
            Case 2              '' Flag
                sVal = IIf(intHotStatus > 1, "flag_red", IIf(intHotStatus > 0, "flag_yellow", "flag_grey")) & ".gif"
            Case Else           '' 0 - None
                sVal = "blank.gif"
        End Select

        Return CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/" & sVal
    End Function
#End Region

#Region " Sub Query for PO Team Mode "
    Public Function GetUserInPOTeamCount(Optional ByVal RoleString As String = "", Optional ByVal POHdrAlias As String = "POHdr", _
        Optional ByVal ContactType As Integer = -1, Optional ByVal UserID As String = "", Optional ByVal IsSrMgmt As Integer = -1, _
        Optional ByVal AssoID As String = "", Optional ByVal ContactID As String = "") As String


        If ContactType < 0 Then ContactType = CommonFxn.User.ContactType
        If ContactType > 0 Then
            If Trim(AssoID) = "" Then AssoID = CommonFxn.User.ContactID
            If Trim(ContactID) = "" Then ContactID = CommonFxn.User.AssoContactID
        Else
            If Trim(UserID) = "" Then UserID = CommonFxn.User.ID
            If IsSrMgmt < 0 Then IsSrMgmt = IIf(CommonFxn.User.IsSrMgmt, 1, 0)
        End If

        Dim strTeamSubQry As String
        strTeamSubQry = ""
        ' -- Associate Login -------------------------------------
        If ContactType = 1 Then          ' Customer
            strTeamSubQry &= " (Select Count(*) From AssoContactRoles acr " & _
                " Where acr.AssoID = POHdr.CustomerID And ISNULL(acr.AssoDeptID,'') = ISNULL(POHdr.DeptID,'') " & _
                "       And acr.AssoID = '" & Trim(AssoID) & "' "
            If Trim(ContactID) <> "" Then strTeamSubQry &= " And acr.AssoContactID = '" & Trim(ContactID) & "' "
            If Trim(RoleString) <> "" And Trim(ContactID) <> "" Then strTeamSubQry &= " And Convert(int, acr.RoleID) in (" & Trim(RoleString) & ") "
            strTeamSubQry &= " ) "
        ElseIf ContactType = 2 Then      ' Vendor
            strTeamSubQry &= " (Select Count(*) From AssoContactRoles acr " & _
                " Where acr.AssoID = POHdr.VendorID And acr.AssoID = '" & Trim(AssoID) & "' "
            If Trim(ContactID) <> "" Then strTeamSubQry &= " And acr.AssoContactID = '" & Trim(ContactID) & "' "
            If Trim(RoleString) <> "" And Trim(ContactID) <> "" Then strTeamSubQry &= " And Convert(int, acr.RoleID) in (" & Trim(RoleString) & ") "
            strTeamSubQry &= " ) "
        Else
            If IsSrMgmt Then
                strTeamSubQry &= "1"
            Else
                strTeamSubQry &= " (Select Count(*) From POTeamUsers " & _
                    " Where POTeamUsers.POID = POHdr.pRowID And POTeamUsers.UserID = '" & Trim(UserID) & "' "
                If Trim(RoleString) <> "" Then strTeamSubQry &= " And Convert(int, POTeamUsers.TeamType) in (" & Trim(RoleString) & ") "
                strTeamSubQry &= " ) "
            End If
        End If
        ' --------------------------------------------------------
        strTeamSubQry = Replace(strTeamSubQry, "POHdr.", POHdrAlias & ".")
        Return strTeamSubQry
    End Function
    Public Function GetTeamSubQuery(ByVal ContactType As Integer, ByVal UserID As String, ByVal AssoID As String, ByVal ContactID As String, Optional ByVal POHdrAlias As String = "POHdr", Optional ByVal RoleString As String = "") As String
        Dim strTeamSubQry As String


        strTeamSubQry = ""
        ' -- Associate Login -------------------------------------
        If ContactType = 1 Then          ' Customer
            strTeamSubQry &= " POHdr.CustomerID = '" & Trim(AssoID) & "' "
            ' If Trim(ContactID) <> "" Then strTeamSubQry &= " And POHdr.BuyerID = '" & Trim(ContactID) & "' "
            If Trim(ContactID) <> "" Then strTeamSubQry &= " And POHdr.CustomerID +'|'+ ISNULL(POHdr.DeptID) " & _
                " in (Select acr.AssoID +'|'+ ISNULL(acr.AssoDeptID,'') From AssoContactRoles acr " & _
                " Where acr.AssoID = POHdr.VendorID And ISNULL(acr.AssoDeptID,'') = ISNULL(POHdr.DeptID) " & _
                "       And acr.AssoContactID = '" & Trim(ContactID) & "' ) "
        ElseIf ContactType = 2 Then      ' Vendor
            strTeamSubQry &= " POHdr.VendorID = '" & AssoID & "' "
            ' If Trim(ContactID) <> "" Then strTeamSubQry &= " And POHdr.MerchID = '" & Trim(ContactID) & "' "
            If Trim(ContactID) <> "" Then strTeamSubQry &= " And POHdr.VendorID in (Select acr.AssoID From AssoContactRoles acr " & _
                " Where acr.AssoID = POHdr.VendorID And acr.AssoContactID = '" & Trim(ContactID) & "' ) "
        Else
            strTeamSubQry &= " POHdr.pRowID in (Select POTeam.POID From POTeam " & _
                " Inner Join SubTeamDtl st on st.SubTeamHdrID = POTeam.TeamID " & _
                "       And st.UserID = '" & Trim(UserID) & "' " & _
                " Where POTeam.POID = POHdr.pRowID ) "
        End If
        ' --------------------------------------------------------
        strTeamSubQry = Replace(strTeamSubQry, "POHdr.", POHdrAlias & ".")
        Return strTeamSubQry
    End Function

    Public Function UpdatePOTeams(ByVal sPOID As String, ByVal sSubTeamHdrID As String, ByVal sField As String, ByVal sTeamType As String) As String
        Dim sQry As String

        If Trim(sPOID) = "" OrElse Trim(sSubTeamHdrID) = "" OrElse Trim(sField) = "" OrElse Val(sTeamType) <= 0 Then Return "Incorrect Parameters"
        If Val(FrontObject.RetrieveInfo("POHdr", "pRowID = '" & Trim(sPOID) & "'", "Status")) > 20 Then Return "PO Status is not Open or On Hold."
        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return "Could not connect to Database, Contact Administrator!!!"

        ' --- Update POHdr ---------------------------------------------------
        sQry = "UPDATE POHdr SET " & Trim(sField) & " = '" & Trim(sSubTeamHdrID) & "',  " & _
            "       recUser='" & CommonFxn.User.ID & "', recDt = GETDATE() " & _
            " WHERE pRowID = '" & Trim(sPOID) & "' AND CONVERT(INT, Status) <= 20 "
        If CommonFxn.ExecuteQuery(sQry) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return "Error. Could not Transfer PO."
        End If
        ' --------------------------------------------------------------------

        ' --- Update POTnA ---------------------------------------------------
        sQry = "UPDATE POTnA SET SubTeamID = POHdr." & Trim(sField) & " , " & _
            " recUser='" & CommonFxn.User.ID & "', recDt = GETDATE() " & _
            " FROM POTnA " & _
            " INNER JOIN POItemDtl ON POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr ON POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " INNER JOIN POHdr ON POHdr.pRowID = POItemHdr.POID " & _
            " WHERE POHdr.pRowID = '" & Trim(sPOID) & "' AND CONVERT(INT, POHdr.Status) <= 20  " & _
            "       AND CONVERT(INT, POTnA.SubTeamType) = " & Val(sTeamType) & " "
        If CommonFxn.ExecuteQuery(sQry) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return "Error. Could not Update TnA."
        End If
        ' --------------------------------------------------------------------

        CommonFxn.ExecuteQuery("Commit Tran")
        Return ""
    End Function
#End Region

#Region " Modification Log "
    Public Function SetValueToDataRowX(ByRef drE As DataRow, ByVal strFieldName As String, ByVal strObjectValue As Object, ByRef ModLog As DataTable, ByVal ContextType As String, ByVal ContextID As String, ByVal ContextTable As String, ByVal ChangeValue As String, Optional ByVal strDataType As String = "", Optional ByVal iDFormat As Int16 = 0) As Boolean
        Dim strChangeValue, strFormat As String
        Dim blnValueDirty As String

        blnValueDirty = False : strChangeValue = ChangeValue
        If strDataType = "D" Then
            Dim strObjVal As String
            strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, iDFormat)
            If Not IsDBNull(drE.Item(strFieldName)) And strObjVal = "Null" Then
                strChangeValue = Replace(ChangeValue, "#old#", CommonFxn.DateCheck.DateToString(drE.Item(strFieldName), iDFormat, True, False))
                strChangeValue = Replace(strChangeValue, "#new#", "blank")
                drE.Item(strFieldName) = DBNull.Value
                blnValueDirty = True
            ElseIf IsDBNull(drE.Item(strFieldName)) And strObjVal <> "Null" Then
                strChangeValue = Replace(Replace(ChangeValue, "#old#", "blank"), "#new#", strObjVal)
                drE.Item(strFieldName) = strObjVal
                blnValueDirty = True
            ElseIf Not IsDBNull(drE.Item(strFieldName)) And strObjVal <> "Null" Then
                If drE.Item(strFieldName) <> strObjVal Then
                    strChangeValue = Replace(Replace(ChangeValue, "#old#", CommonFxn.DateCheck.DateToString(drE.Item(strFieldName), iDFormat, True, False)), "#new#", strObjVal)
                    drE.Item(strFieldName) = CommonFxn.DateCheck.GetStringToDate(strObjVal, iDFormat)
                    drE.Item(strFieldName) = strObjVal
                    blnValueDirty = True
                End If
            End If
        Else
            If drE.Item(strFieldName) <> strObjectValue Then
                If strDataType = "N" Then
                    strFormat = "##,##0" & IIf(iDFormat > 0, "." & Replace(Space(iDFormat), " ", "#"), "")
                    strChangeValue = Replace(Replace(ChangeValue, "#old#", Format(drE.Item(strFieldName), strFormat)), "#new#", Format(strObjectValue, strFormat))
                Else
                    strChangeValue = Replace(ChangeValue, "#old#", IIf(Trim(drE.Item(strFieldName)) = "", "blank", Trim(drE.Item(strFieldName))))
                    strChangeValue = Replace(strChangeValue, "#new#", IIf(Trim(strObjectValue) = "", "blank", Trim(strObjectValue)))
                End If
                drE.Item(strFieldName) = strObjectValue
                blnValueDirty = True
            End If
        End If

        If blnValueDirty Then
            SetModLog(ModLog, ContextType, ContextID, ContextTable, strChangeValue)
        End If
        Return blnValueDirty
    End Function

    Public Sub SetModLog(ByRef ModLog As DataTable, ByVal ContextType As String, ByVal ContextID As String, ByVal ContextTable As String, ByVal ChangeDescr As String)
        Dim drow As DataRow
        drow = ModLog.NewRow()
        drow.Item("ContextType") = ContextType
        drow.Item("ContextID") = ContextID
        drow.Item("ContextTable") = ContextTable
        drow.Item("ChangeDescr") = ChangeDescr
        ModLog.Rows.Add(drow)
    End Sub
    Public Sub UpdateModLog(ByRef ModLog As DataTable)
        Dim intLoop As Integer
        For intLoop = 0 To ModLog.Rows.Count - 1
            InsertModLog(ModLog.Rows(intLoop).Item("ContextType"), ModLog.Rows(intLoop).Item("ContextID"), ModLog.Rows(intLoop).Item("ContextTable"), ModLog.Rows(intLoop).Item("ChangeDescr"))
        Next
    End Sub
    Public Function InsertModLog(ByVal ContextType As String, ByVal ContextID As String, ByVal ContextTable As String, ByVal ChangeDescr As String) As Integer
        strQry = "Insert into ModLog ( ContextType, ContextID, ContextTable, ChangeDescr, recUser, recDt) " & _
            " values ( '" & ContextType & "', '" & ContextID & "', '" & ContextTable & "', " & _
            " '" & Replace(ChangeDescr, "'", "''") & "', " & _
            " '" & CommonFxn.User.ID & "', getdate() ) "
        InsertModLog = CommonFxn.ExecuteQuery(strQry)
    End Function
    Public Function InsertModLog(ByRef drE As DataRow, ByRef drP As DataRow, ByVal strFldE As String, ByVal strFldP As String, ByVal ContextType As String, ByVal ContextID As String, ByVal ContextTable As String, ByVal ChangeValue As String, Optional ByVal strDataType As String = "", Optional ByVal iDFormat As Int16 = 0) As Boolean
        Dim strChangeValue, strFormat As String
        Dim blnValueDirty As String

        blnValueDirty = False : strChangeValue = ChangeValue
        If strDataType = "D" Then
            Dim strObjVal As String
            strObjVal = CommonFxn.DateCheck.GetNearestDate(drP.Item(strFldP), iDFormat)
            If Not IsDBNull(drE.Item(strFldE)) And strObjVal = "Null" Then
                strChangeValue = Replace(ChangeValue, "#old#", CommonFxn.DateCheck.DateToString(drE.Item(strFldE), iDFormat, True, False))
                strChangeValue = Replace(strChangeValue, "#new#", "blank")
                drE.Item(strFldE) = DBNull.Value
                blnValueDirty = True
            ElseIf IsDBNull(drE.Item(strFldE)) And strObjVal <> "Null" Then
                strChangeValue = Replace(Replace(ChangeValue, "#old#", "blank"), "#new#", strObjVal)
                drE.Item(strFldE) = strObjVal
                blnValueDirty = True
            ElseIf Not IsDBNull(drE.Item(strFldE)) And strObjVal <> "Null" Then
                If drE.Item(strFldE) <> strObjVal Then
                    strChangeValue = Replace(Replace(ChangeValue, "#old#", CommonFxn.DateCheck.DateToString(drE.Item(strFldE), iDFormat, True, False)), "#new#", strObjVal)
                    drE.Item(strFldE) = CommonFxn.DateCheck.GetStringToDate(strObjVal, iDFormat)
                    drE.Item(strFldE) = strObjVal
                    blnValueDirty = True
                End If
            End If
        Else
            If drE.Item(strFldE) <> drP.Item(strFldP) Then
                If strDataType = "N" Then
                    strFormat = "##,##0" & IIf(iDFormat > 0, "." & Replace(Space(iDFormat), " ", "#"), "")
                    strChangeValue = Replace(Replace(ChangeValue, "#old#", Format(drE.Item(strFldE), strFormat)), "#new#", Format(drP.Item(strFldP), strFormat))
                Else
                    strChangeValue = Replace(ChangeValue, "#old#", IIf(Trim(drE.Item(strFldE)) = "", "blank", Trim(drE.Item(strFldE))))
                    strChangeValue = Replace(strChangeValue, "#new#", IIf(Trim(drP.Item(strFldP)) = "", "blank", Trim(drP.Item(strFldP))))
                End If
                drE.Item(strFldE) = drP.Item(strFldP)
                blnValueDirty = True
            End If
        End If

        If blnValueDirty Then
            InsertModLog(ContextType, ContextID, ContextTable, strChangeValue)
        End If
        Return blnValueDirty
    End Function
    Public Function CreateModLog() As DataTable
        strQry = "Select ContextType, ContextID, ContextTable, ChangeDescr " & _
                " From ModLog Where 1=2 "
        ds = CommonFxn.GetData(strQry)
        CreateModLog = ds.Tables(0)
    End Function
#Region " New Style Add (After T & A Generation) but not on the same day "
    Public Sub InsertModLogIfSKUAddedAfterTnA(ByVal strPOID As String, ByVal strPOItemHdrID As String, ByVal strItemRef As String)
        Dim strSql As String

        strSql = "Select Count(*) From POTnA " & _
            " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " Where POHdr.pRowID = '" & strPOID & "' " & _
            "       And (Year(POTnA.recDt) * 10000) + (Month(POTnA.recDt) * 100) + (Day(POTnA.recDt)) < (Year(getdate()) * 10000) + (Month(getdate()) * 100) + (Day(getdate())) "
        ds = CommonFxn.GetData(strSql)
        If ds.Tables(0).Rows(0).Item(0) > 0 Then
            InsertModLog("046", strPOItemHdrID, "POItemHdr", "New style " & strItemRef & " added after the work has started for the purchase order")
        End If
    End Sub
#End Region
#End Region

#Region " Update PO Status "
    Public Function SavePOStatus(ByVal strPOID As String, ByVal strStatus As String, ByVal strCancelReason As String) As String
        Dim arrCancelReason() As String
        Dim dblShippedQty As Double

        If Val(strStatus) >= 50 And Val(strStatus) < 70 Then
            dblShippedQty = GetPOItemShippedQty(strPOID, "")
            If Val(strStatus) = 50 Then      ' Cancel
                If dblShippedQty > 0 Then Return "Some of Item is shipped. Cannot Cancel PO"
            ElseIf Val(strStatus) = 65 And Not CommonFxn.GetOption("301015024") Then      ' Close
                If dblShippedQty = 0 Then Return "None of the items are shipped. Cannot Close PO"
                If GetPOItemTnAStatus(strPOID, "", "POItemHdr.Status < 50") > 0 Then Return "Some Activities in TnA are still incomplete. Cannot Close PO"
            End If
        End If

        strQry = " Update POHDr Set Status = '" & strStatus & "', "

        If Val(strStatus) = 50 Then
            arrCancelReason = strCancelReason.Split("|")
            strQry &= " POCancelReasonID = " & IIf(Trim(arrCancelReason(0)) = "", "null", "'" & Trim(arrCancelReason(0)) & "'") & ", " & _
                " POCancelReasonDescr = '" & Replace(Trim(arrCancelReason(1)), "'", "''") & "', "
        End If
        strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strPOID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            Return "Cannot set status"
        End If

        If Val(strStatus) = 20 Or Val(strStatus) = 50 Or Val(strStatus) = 65 Then
            InsertModLog(IIf(Val(strStatus) = 50, "027", IIf(Val(strStatus) = 20, "029", "028")), strPOID, "POHdr", "PO Status changed to " & IIf(Val(strStatus) = 50, "Cancelled", IIf(Val(strStatus) = 20, "On Hold", "Closed")))
        End If
        Return ""
    End Function

    Public Function SavePOItemStatus(ByVal strRowID As String, ByVal intStatus As Int16, ByVal strCancelReason As String) As String
        Dim arrCancelReason() As String
        Dim dblShippedQty As Double

        If intStatus >= 50 And intStatus < 70 Then
            dblShippedQty = GetPOItemShippedQty("", strRowID)
            If intStatus = 50 Then      ' Cancel
                If dblShippedQty > 0 Then Return "Item is shipped. Cannot Cancel"
            ElseIf intStatus = 65 And Not CommonFxn.GetOption("301015024") Then      ' Close
                If dblShippedQty = 0 Then Return "Item is yet not shipped. Cannot Close"
                If GetPOItemTnAStatus("", strRowID, "POItemHdr.Status < 50") > 0 Then Return "Some Activities in TnA are still incomplete. Cannot Close"
            End If
        End If

        strQry = "Update POItemHdr Set Status = '" & intStatus & "', "
        If intStatus = 50 Then
            arrCancelReason = strCancelReason.Split("|")
            If arrCancelReason.Length < 2 Then ReDim Preserve arrCancelReason(1)
            strQry &= " POItemCancelReasonID = " & IIf(Trim(arrCancelReason(0)) = "", "null", "'" & Trim(arrCancelReason(0)) & "'") & ", " & _
                " POItemCancelReasonDescr = '" & Replace(Trim(arrCancelReason(1)), "'", "''") & "', "
        End If

        strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strRowID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            Return "Cannot set status"
        End If

        If intStatus = 20 Or intStatus = 50 Or intStatus = 65 Then
            InsertModLog(IIf(intStatus = 50, "047", IIf(intStatus = 20, "049", "048")), strRowID, "POItemHdr", "PO Item Status changed to " & IIf(intStatus = 50, "Cancelled", IIf(intStatus = 20, "On Hold", "Closed")))
        End If
        Return ""
    End Function

    Public Function GetPOItemShippedQty(ByVal strPOID As String, Optional ByVal strPOItemID As String = "", Optional ByVal strAddOnFilter As String = "") As Double
        strQry = " Select ISNULL(SUM(POItemHdr.ShippedQty),0) As ShippedQty " & _
            " From POItemHdr " & _
            " Where 1=1 "
        If Trim(strPOItemID) <> "" Then
            strQry &= " And POItemHdr.pRowID = '" & Trim(strPOItemID) & "' "
        Else
            strQry &= " And POItemHdr.POID = '" & Trim(strPOID) & "' "
        End If
        If Trim(strAddOnFilter) <> "" Then strQry &= " And " & Trim(strAddOnFilter)
        ' -----------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)

        GetPOItemShippedQty = ds.Tables(0).Rows(0).Item(0)
    End Function
    Public Function GetPOItemTnAStatus(ByVal strPOID As String, Optional ByVal strPOItemID As String = "", Optional ByVal strAddOnFilter As String = "") As Integer
        ' ----- Check if All activities of a TnA is complete --------------------
        strQry = " Select Count(*) From POItemHdr " & _
            " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            " Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActualDt is null " & _
            " Where 1=1 "
        If Trim(strPOItemID) <> "" Then
            strQry &= " And POItemHdr.pRowID = '" & Trim(strPOItemID) & "' "
        Else
            strQry &= " And POItemHdr.POID = '" & Trim(strPOID) & "' "
        End If
        If Trim(strAddOnFilter) <> "" Then strQry &= " And " & Trim(strAddOnFilter)
        ' -----------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)

        GetPOItemTnAStatus = IIf(ds.Tables(0).Rows(0).Item(0) > 0, "1", "0")
    End Function
    Public Function ParseContainer(ByVal strContainerID As String) As Int16
        Dim intLoop, intContainerID As Int16

        '----- Check Container for the PO ---------------------------------
        If Trim(strContainerID) = "" Then Return 0
        '------------------------------------------------------------------

        '-------- Load Container Mapping For Loadability ------------------
        strQry = " Select Top 1 " & _
            " ISNULL(co.Container20FT,'') As Container20FT, ISNULL(co.Container40FT,'') As Container40FT, " & _
            " ISNULL(co.Container40HQ,'') As Container40HQ, ISNULL(co.Container45FT,'') As Container45FT " & _
            " From CompanyMaster co "
        ds = CommonFxn.GetData(strQry)
        '------------------------------------------------------------------

        '----- Check If Container is Standard -----------------------------
        intContainerID = 0
        For intLoop = 0 To 3
            If Trim(ds.Tables(0).Rows(0).Item(intLoop)) = Trim(strContainerID) Then
                Return intLoop + 1
            End If
        Next
        '------------------------------------------------------------------

        Return 0
    End Function

    Public Function ComputePO_CBM_Weight(ByVal strPOID As String, Optional ByVal blnUpdatePOItemCBM As Boolean = True, Optional ByVal blnUpdatePOCBM As Boolean = True) As String
        Dim strQuery As String

        ' --- Update CBM & Weight ---------------------------------------------
        If blnUpdatePOItemCBM Then
            strQuery = " Update POItemHdr SET " & _
                "   CBM = (CASE WHEN im.CBM > 0 Then im.CBM ELSE POItem.CBM END), " & _
                "   Weight = (CASE WHEN im.Weight > 0 Then im.Weight ELSE POItem.Weight END) " & _
                " FROM POItemHdr POItem " & _
                " INNER JOIN ItemMst im on im.pRowID = POItem.ItemID " & _
                " Where POID = '" & Trim(strPOID) & "' "
            CommonFxn.ExecuteQuery(strQuery)
        End If
        ' ---------------------------------------------------------------------

        ' --- Get Carton Dimensions -------------------------------------------
        If blnUpdatePOCBM Then
            strQuery = " UPDATE POHdr SET " & _
                "   CBM = (CASE WHEN POItem.POCBM > 0 Then POItem.POCBM ELSE PO.CBM END), " & _
                "   Weight = (CASE WHEN POItem.POWeight > 0 Then POItem.POWeight ELSE PO.Weight END), " & _
                "   WeightUnit = POItem.POWeightUnit " & _
                " FROM POHdr PO " & _
                " INNER JOIN ( " & _
                "               SELECT POItem.POID, ISNULL(SUM(POItem.CBM * POItem.Qty),0) As POCBM, " & _
                "                   ISNULL(SUM(POItem.Weight * POItem.Qty),0) As POWeight,  ISNULL(MIN(POItem.WeightUnit),0) As POWeightUnit " & _
                "               FROM POItemHdr POItem " & _
                "               Group by POItem.POID " & _
                "           ) POItem on POItem.POID = PO.pRowID " & _
                " Where PO.pRowID = '" & Trim(strPOID) & "' "
            CommonFxn.ExecuteQuery(strQuery)
        End If
        ' ---------------------------------------------------------------------
        Return ""
    End Function
#End Region

#Region " Update Item Status "  'Region and Function in reagion created by Ashish 

    Public Function SaveItemStatus(ByVal strItemID As String, ByVal intEnable As Integer, ByVal strCancelReason As String, ByVal strItemCode As String, Optional ByVal strModuleCode As String = "") As Boolean
        Dim arrCancelReason() As String
        Dim ds As DataSet

        ' --- Check If Status is changed ---------------------
        strQry = " Select recEnable from ItemMst " & _
            " Where pRowID = '" & Trim(strItemID) & "' " & _
            "   And recEnable <> " & intEnable & " "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return False
        ' ---------------------------------------------------

        ' --- Get Status Change ------------------------------
        arrCancelReason = strCancelReason.Split("|")
        If arrCancelReason.Length < 3 Then ReDim Preserve arrCancelReason(2)
        arrCancelReason(2) = CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrCancelReason(2)))

        strCancelReason = Trim(arrCancelReason(1))
        If Trim(strCancelReason) = "" Then
            strCancelReason = FrontObject.RetrieveInfo("GenMst", "pGenRowId='" & Trim(arrCancelReason(0)) & "'", "MainDescr")
        End If
        If Trim(strCancelReason) = "" Then Return False
        ' ---------------------------------------------------

        ' --- Update Status ----------------------------------
        strQry = "Update ItemMst set recEnable = " & Val(intEnable) & ", " & _
            " StatusCancelID = " & IIf(Trim(arrCancelReason(0)) = "", "null", "'" & Trim(arrCancelReason(0)) & "'") & ", " & _
            " StatusCancelDescr = '" & Replace(Trim(arrCancelReason(1)), "'", "''") & "', " & _
            " StatusDate = " & IIf(Trim(arrCancelReason(2)) = "" Or LCase(Trim(arrCancelReason(2))) = "null", "getDate()", Trim(arrCancelReason(2))) & ", " & _
            " recUser = '" & CommonFxn.User.ID & "' " & _
            " where pRowId='" & Trim(strItemID) & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' ---------------------------------------------------

        ' --- Insert Comment in Comment Log -----------------
        strQry = "Item '" & Trim(strItemCode) & "' is " & IIf(intEnable = 1, "Re-continued", "Dis-continued") _
            & " on " & IIf(Trim(arrCancelReason(2)) = "" Or LCase(Trim(arrCancelReason(2))) = "null", Now.ToString("d-MMM-yyyy"), Trim(arrCancelReason(2))) _
            & " by " & Trim(CommonFxn.User.Name) & " "
        If Trim(strModuleCode) <> "" Then strQry &= strModuleCode
        strQry &= "<br />Reason: " & Trim(strCancelReason) & ""
        InsertComment("11", strItemID, strQry)
        ' ---------------------------------------------------

        Return True
    End Function

    Public Function RemoveItemSizePack(ByVal strItemSizePackID As String) As String
        Dim intCanDelete As Int16
        intCanDelete = 0

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

        '---------------------- SizePackDetails -----------------------
        If intCanDelete >= 0 Then
            strQry = "Delete ItemMstSizePackDetails Where ItemSizePackID = '" & strItemSizePackID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        '---------------------- SizePackHeader -----------------------
        If intCanDelete >= 0 Then
            strQry = "Delete ItemMstSizePack Where pRowID = '" & strItemSizePackID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If


        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Size Pack"
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function

#End Region

#Region " Generate Sample TnA "
    Public Function GenerateSampleTnA(ByVal strSampleRequestID As String, ByVal dtColor As DataTable, ByVal dtComponent As DataTable, Optional ByVal blnForce As Boolean = False) As Boolean
        Dim dtSampleRequest, dtTnADtl As DataTable
        Dim intLoop, intColorLoop, intComponentLoop, intDaysReqd, intActivityRows1, intActivityRows2, intDaysDifference, intAddDays, intExtraDays As Integer
        Dim strSql, strDaysReqd, strNewRowID, strSubTeamID, strSubTeamType, strColorID, strSRComponentRowID As String
        Dim dtStartDate, dtEndDate, dtStartEstimatedDt, dtEstimatedDt As Date
        Dim blnCanPlanOnHoliday As Boolean

        ' ======== Check if TnA is already generated =========================================================
        intLoop = FrontObject.RetrieveInfo("SmplTnA", "SRID = '" & Trim(strSampleRequestID) & "' ", "Count(*)")
        If intLoop > 0 And Not blnForce Then Return True
        ' ====================================================================================================

        ' ======== Check, if TnA can be generated ============================================================
        strSql = " Select SmplR.pRowID, SmplR.RecvdDt, SmplR.ReqdDt, SmplR.Status, SmplR.TnADays As SRTnADays, " & _
            " ISNULL(SmplR.RqstDT,getdate()) As RqstDT, ISNULL(SmplR.TnAEndDT,ISNULL(SmplR.ReqdDt,getdate()) ) As TnAEndDT, " & _
            " SmplR.ItemID, ISNULL(ItemMst.STTnAID,ISNULL(cust.SRWorkFlowID,ISNULL(gdProd.SubDescr,''))) as TnAID, " & _
            "       ISNULL(TnAMst.ProdRoute,'') As TnADescr, ISNULL(TnAMst.CalenderDays,0) As TnADays, " & _
            " ISNULL(SmplR.MRTeam,'')  As MRTeamID, " & _
            " ISNULL(SmplR.LRID,'') As LRTeamID, ISNULL(SmplR.QRID,'') As QRTeamID, ISNULL(SmplR.QPAID,'') QPATeamID, " & _
            " TnAWorkStarted = ISNULL((Select Count(*) From SmplTnA actTnA " & _
            "                       Where actTnA.SRID = SmplR.pRowID " & _
            "                           And ( " & _
            "                                   (actTnA.ActualDt is not Null And actTnA.recEnable = 1 ) " & _
            "                                   Or actTnA.pRowID in (SELECT c.ContextID FROM Comment c Where c.ContextType='63' And c.ContextID = actTnA.pRowID) " & _
            "                                   Or actTnA.pRowID in (SELECT c.ContextID FROM Enclosures c Where c.ContextType='63' And c.ContextID = actTnA.pRowID) " & _
            "                                   Or actTnA.pRowID in (SELECT c.SmplTnAID FROM SmplTnASubActDtl c Where c.SmplTnAID = actTnA.pRowID) " & _
            "                               ) " & _
            "                   ),0), " & _
            " SmplR.recDt " & _
            " From SampleRqstHdr SmplR " & _
            " Left Join AssoHeader Cust On Cust.pRowID = SmplR.CustomerID " & _
            " Left Join ItemMst ItemMst On ItemMst.pRowID = SmplR.ItemID " & _
            "       Left Join GenMst gdProd On gdProd.pGenRowID = ItemMst.ProdID And gdProd.GenID ='035' " & _
            " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(ItemMst.STTnAID,ISNULL(cust.SRWorkFlowID,gdProd.SubDescr)) " & _
            " Where SmplR.pRowID = '" & Trim(strSampleRequestID) & "' "
        ds = CommonFxn.GetData(strSql)
        dtSampleRequest = ds.Tables(0)
        If dtSampleRequest.Rows.Count < 1 Then Return False

        If IsDBNull(dtSampleRequest.Rows(0).Item("RqstDT")) Or IsDBNull(dtSampleRequest.Rows(0).Item("TnAEndDT")) _
                Or Val(dtSampleRequest.Rows(0).Item("Status")) > 0 _
                Or Val(dtSampleRequest.Rows(0).Item("TnAWorkStarted")) > 0 Then Return False
        ' ----------------------------------------------------------------------------
        ' ====================================================================================================

        ' ======== Clear Old TnA, if any =====================================================================
        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            Return False
        End If

        ' -- Delete T n A ------------------------------------------------------------
        strSql = " Delete SmplTnATargetRevision " & _
            " Where SmplTnAID in (Select SmplTnA.pRowID From SmplTnA " & _
            "                       Where SmplTnA.pRowID = SmplTnATargetRevision.SmplTnAID AND SmplTnA.SRID = '" & Trim(strSampleRequestID) & "'" & _
            "                   ) "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If

        strSql = " Delete SmplTnA Where SRID = '" & Trim(strSampleRequestID) & "' "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' ----------------------------------------------------------------------------
        ' ====================================================================================================

        ' ======== Load Sample Details =======================================================================
        ' -- Set SR TnA End Date -----------------------------------------------------
        '' 0~Required By Date - Padding Days|1~Request Date + TnA Calendar Days
        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~51")) > 0 _
                AndAlso Not IsDBNull(dtSampleRequest.Rows(0).Item("RqstDT")) AndAlso Val(dtSampleRequest.Rows(0).Item("TnADays")) > 0 Then
            dtStartDate = dtSampleRequest.Rows(0).Item("RqstDT")
            dtEndDate = dtStartDate.AddDays(Val(dtSampleRequest.Rows(0).Item("TnADays")))
            'If dtEndDate.Subtract(dtSampleRequest.Rows(0).Item("ReqdDt")).Days <= 0 Then
            dtSampleRequest.Rows(0).Item("TnAEndDT") = CommonFxn.DateCheck.DateToString(dtEndDate)
            strSql = " UPDATE SampleRqstHdr SET TnAEndDT = '" & CommonFxn.DateCheck.DateToString(dtEndDate) & "' " & _
                " Where pRowID = '" & Trim(strSampleRequestID) & "' "
            If CommonFxn.ExecuteQuery(strSql) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            'End If
        End If
        ' ----------------------------------------------------------------------------
        ' ====================================================================================================

        ' ======== Load Sample Details =======================================================================
        ' -- Load Color Matix --------------------------------------------------------
        If IsNothing(dtColor) Then
            strSql = " Select SC.pRowID, SC.ColorID, GenMst.MainDescr As ColorDescr " & _
                " From SampleRqstColor SC " & _
                " Inner Join GenMst ON GenMst.pGenRowID = SC.ColorID " & _
                " Where SRID = '" & Trim(strSampleRequestID) & "' " & _
                " Order by pRowID "
            ds = CommonFxn.GetData(strSql)
            dtColor = ds.Tables(0)
        End If
        '-----------------------------------------------------------------------------

        ' -- Load Component Matrix ---------------------------------------------------
        If IsNothing(dtComponent) Then
            strSql = " Select pRowID, CompDescr " & _
              " From SampleComponent " & _
              " Where SRID = '" & Trim(strSampleRequestID) & "' " & _
              " Order by pRowID "
            ds = CommonFxn.GetData(strSql)
            dtComponent = ds.Tables(0)
        End If
        '-----------------------------------------------------------------------------
        ' ====================================================================================================

        ' ======== Initialize TnA Config =====================================================================
        ' -- Initialize Variables -------------------------------------------------------
        blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0
        dtStartDate = dtSampleRequest.Rows(0).Item("RqstDT")
        dtEndDate = dtSampleRequest.Rows(0).Item("TnAEndDT")
        If Not blnCanPlanOnHoliday Then
            dtStartDate = FrontObject.GetWorkingDay(dtStartDate, 1)
            dtEndDate = FrontObject.GetWorkingDay(dtEndDate, -1)
        End If
        If CommonFxn.DateCheck.GetDatesDifference(dtStartDate, dtEndDate) < 0 Then
            dtEstimatedDt = dtEndDate : dtEndDate = dtStartDate : dtStartDate = dtEstimatedDt
        End If
        intDaysDifference = CommonFxn.DateCheck.GetDatesDifference(dtStartDate, dtEndDate)
        ' -------------------------------------------------------------------------------

        ' -- Load TnA Template ----------------------------------------------------------
        If Trim(dtSampleRequest.Rows(0).Item("TnAID")) <> "" Then
            strDaysReqd = IIf(intDaysDifference < dtSampleRequest.Rows(0).Item("TnADays"), "StartsAfter", "DaysReqd")
            strSql = " Select tm.ActivityID, tm." & strDaysReqd & " As DaysReqd, tm.StartsAfter As StartDays, tm.DaysReqd As EndDays, " & _
                " ISNULL(numVal4,0) As IsColor, ISNULL(numVal6,0) As IsComponent, ISNULL(gdActivity.numVal3,0) As ActivityType, " & _
                " tm.ResponsibilityID, Convert(int, tm.JointResponsibilityID) As JointResponsibilityID, " & _
                " Convert(datetime,null) As StartEstimatedDt, Convert(datetime,null) As EstimatedDt, Convert(char(2),'') As SubActivityID " & _
                " From TnAInspecRoute tm " & _
                " Left Join GenMst gdActivity on gdActivity.GenID = '047' And gdActivity.pGenRowID = tm.ActivityID " & _
                " Where tm.TnAHdrID = '" & Trim(dtSampleRequest.Rows(0).Item("TnAID")) & "' " & _
                " Order by EndDays, StartDays, ActivityID, ActivityID1 "
        Else
            strSql = " Select pGenRowID As ActivityID, numVal1 As DaysReqd, numVal1 As StartDays, numVal1 As EndDays, " & _
                " ISNULL(numVal4,0) As IsColor, ISNULL(numVal6,0) As IsComponent, ISNULL(numVal3,0) As ActivityType, " & _
                " chrVal1 As ResponsibilityID, 0 As JointResponsibilityID, " & _
                " Convert(datetime,null) As StartEstimatedDt, Convert(datetime,null) As EstimatedDt, Convert(char(2),'') As SubActivityID " & _
                " From GenMst Where GenID = '047' and numVal2 = 1 and recEnable = 1 " & _
                " Order by DaysReqd, ActivityID "
        End If

        ds = CommonFxn.GetData(strSql)
        If ds.Tables(0).Rows.Count < 1 Then
            CommonFxn.ExecuteQuery("Commit Tran")
            Return False
        End If
        dtTnADtl = ds.Tables(0)
        intDaysReqd = FrontObject.ComputeDataTable(dtTnADtl, "MAX(DaysReqd)", "1=1")
        ' -------------------------------------------------------------------------------
        ' ====================================================================================================

        ' ======== Generate TnA ==============================================================================
        For intLoop = 0 To dtTnADtl.Rows.Count - 1
            dtEstimatedDt = dtStartDate
            dtStartEstimatedDt = dtStartDate

            ' -- Calculate Target Date(s) ---------------------------------------------------
            If dtTnADtl.Rows(intLoop).Item("ActivityType") <= 1 Then
                intAddDays = dtTnADtl.Rows(intLoop).Item("DaysReqd")
                intExtraDays = (intDaysDifference - intDaysReqd)
                intExtraDays = (intExtraDays * intAddDays) / IIf(intDaysReqd <= 0, 1, intDaysReqd)
                intAddDays += intExtraDays

                dtTnADtl.Rows(intLoop).Item("EstimatedDt") = dtEstimatedDt.AddDays(intAddDays)
                If Not blnCanPlanOnHoliday Then dtTnADtl.Rows(intLoop).Item("EstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(intLoop).Item("EstimatedDt"), -1)
                dtTnADtl.Rows(intLoop).Item("StartEstimatedDt") = dtTnADtl.Rows(intLoop).Item("EstimatedDt")

            Else
                intAddDays = dtTnADtl.Rows(intLoop).Item("StartDays")
                intExtraDays = (intDaysDifference - intDaysReqd)
                intExtraDays = (intExtraDays * intAddDays) / IIf(intDaysReqd <= 0, 1, intDaysReqd)
                intAddDays += intExtraDays

                dtTnADtl.Rows(intLoop).Item("StartEstimatedDt") = dtStartEstimatedDt.AddDays(intAddDays)
                If Not blnCanPlanOnHoliday Then dtTnADtl.Rows(intLoop).Item("StartEstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(intLoop).Item("StartEstimatedDt"), -1)

                intAddDays = dtTnADtl.Rows(intLoop).Item("EndDays")
                intExtraDays = (intDaysDifference - intDaysReqd)
                intExtraDays = (intExtraDays * intAddDays) / IIf(intDaysReqd <= 0, 1, intDaysReqd)
                intAddDays += intExtraDays

                dtTnADtl.Rows(intLoop).Item("EstimatedDt") = dtEstimatedDt.AddDays(intAddDays)
                If Not blnCanPlanOnHoliday Then dtTnADtl.Rows(intLoop).Item("EstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(intLoop).Item("EstimatedDt"), -1)
            End If
            ' -------------------------------------------------------------------------------

            ' -- Get Sub-Activity, if Applicable --------------------------------------------
            If InStr("__5__6__7__8__", "_" & Format(Val(dtTnADtl.Rows(intLoop).Item("ActivityType")), "0") & "_") > 0 Then
                dtTnADtl.Rows(intLoop)("SubActivityID") = GetFirstSubActivity(Trim(dtTnADtl.Rows(intLoop).Item("ActivityID")), 0, "047")
            End If
            ' -------------------------------------------------------------------------------

            ' -- Identify Team / Responsibility ---------------------------------------------
            If Trim(dtTnADtl.Rows(intLoop).Item("ResponsibilityID")) = "02" And Trim(dtSampleRequest.Rows(0).Item("LRTeamID")) <> "" Then
                strSubTeamType = "02" : strSubTeamID = Trim(dtSampleRequest.Rows(0).Item("LRTeamID"))
            ElseIf Trim(dtTnADtl.Rows(intLoop).Item("ResponsibilityID")) = "03" And Trim(dtSampleRequest.Rows(0).Item("QRTeamID")) <> "" Then
                strSubTeamType = "03" : strSubTeamID = Trim(dtSampleRequest.Rows(0).Item("QRTeamID"))
            ElseIf Trim(dtTnADtl.Rows(intLoop).Item("ResponsibilityID")) = "04" And Trim(dtSampleRequest.Rows(0).Item("QPATeamID")) <> "" Then
                strSubTeamType = "04" : strSubTeamID = Trim(dtSampleRequest.Rows(0).Item("QPATeamID"))
            Else
                strSubTeamType = "01" : strSubTeamID = Trim(dtSampleRequest.Rows(0).Item("MRTeamID"))
            End If
            ' -------------------------------------------------------------------------------

            intActivityRows1 = IIf(dtTnADtl.Rows(intLoop).Item("IsColor") > 0 And dtColor.Rows.Count > 0, dtColor.Rows.Count, 1)
            intActivityRows2 = IIf(dtTnADtl.Rows(intLoop).Item("IsComponent") > 0 And dtComponent.Rows.Count > 0, dtComponent.Rows.Count, 1)
            For intColorLoop = 0 To intActivityRows1 - 1
                For intComponentLoop = 0 To intActivityRows2 - 1
                    strColorID = "" : strSRComponentRowID = ""
                    If dtTnADtl.Rows(intLoop).Item("IsColor") And dtColor.Rows.Count > 0 Then
                        strColorID = dtColor.Rows(intColorLoop).Item("pRowID")
                    End If
                    If dtTnADtl.Rows(intLoop).Item("IsComponent") And dtComponent.Rows.Count > 0 Then
                        strSRComponentRowID = dtComponent.Rows(intComponentLoop).Item("pRowID")
                    End If

                    strNewRowID = CommonFxn.GenerateNewID("SmplTnA")
                    strSql = " Insert into SmplTnA (pRowID, LocID, SRID, ActivityID, SRColorRowID, SRComponentRowID, NotRqd, " & _
                        " StartEstimatedDt, EstimatedDt, StartActualDt, ActualDt, SubTeamType, SubTeamID, " & _
                        " JointResponsibilityID, SubActDueID, SubActEstimatedDt, recEnable, recDirty, recUser) " & _
                        " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(strSampleRequestID) & "', '" & dtTnADtl.Rows(intLoop).Item("ActivityID") & "', " & _
                        " " & IIf(Trim(strColorID) = "", "null", "'" & strColorID & "'") & ", " & _
                        " " & IIf(Trim(strSRComponentRowID) = "", "null", "'" & strSRComponentRowID & "'") & ", 0, " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intLoop).Item("StartEstimatedDt"), 1), 1) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intLoop).Item("EstimatedDt"), 1), 1) & ", " & _
                        " null, null, '" & Trim(strSubTeamType) & "', " & _
                        " " & IIf(Trim(strSubTeamID) = "", "null", "'" & Trim(strSubTeamID) & "'") & ", " & _
                        " '" & Format(dtTnADtl.Rows(intLoop).Item("JointResponsibilityID"), "00") & "', " & _
                        " " & IIf(Trim(dtTnADtl.Rows(intLoop).Item("SubActivityID")) = "", "null", "'" & Trim(dtTnADtl.Rows(intLoop).Item("SubActivityID")) & "'") & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intLoop).Item("EstimatedDt"), 1), 1) & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "') "
                    If CommonFxn.ExecuteQuery(strSql) < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Return False
                    End If
                Next
            Next
        Next
        ' ====================================================================================================

        CommonFxn.ExecuteQuery("Commit Tran")
        Return True
    End Function
#End Region

#Region " Generate / Revise PO TnA "
    Public Function GeneratePOTnA(ByVal strPOID As String) As Boolean
        Dim intLoop As Integer
        Dim strSql As String
        Dim dtContextInfo As DataTable

        ' ======== Check, if PO TnA can be generated =========================================================
        strSql = " Select POItemDtl.pRowID As POItemDtlRowID, " & _
            "   ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) as TnAID, " & _
            " ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate,POHdr.recAddDt)) As TnAStartDt, " & _
            " ISNULL(POItemHdr.ExFactory,ISNULL(POItemHdr.ConfirmDelDt,POItemHdr.DeliveryDt)) As TnAEndDt " & _
            " From POItemDtl " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            "       Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
            " Left Join ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID  " & _
            "       Left Join GenMst gdProd On gdProd.pGenRowID = DtlItm.ProdID And gdProd.GenID ='035' " & _
            " Where POItemHdr.POID = '" & Trim(strPOID) & "' " & _
            "       AND POItemHdr.Status in (0,20) AND CONVERT(int,POHdr.Status) in (0,20,70) " & _
            "       AND ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) <> '' " & _
            "       AND POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
            "           Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
            " Order by POItemDtl.pRowID "
        ds = CommonFxn.GetData(strSql)
        dtContextInfo = ds.Tables(0)
        ' ====================================================================================================

        ' ======== Generate TnA ==============================================================================
        For intLoop = 0 To dtContextInfo.Rows.Count - 1
            GeneratePOTnA(Trim(dtContextInfo.Rows(intLoop).Item("POItemDtlRowID")), dtContextInfo.Rows(intLoop).Item("TnAStartDt"), dtContextInfo.Rows(intLoop).Item("TnAEndDt"))
        Next
        ' ====================================================================================================

        Return True
    End Function
    Public Function GeneratePOTnA(ByVal strPOItemDtlID As String, ByVal dtStartDate As Object, ByVal dtEndDate As Object) As Boolean
        Dim intloop, intDaysDifference, intDaysReqd, intAddDays, intExtraDays As Integer
        Dim strView, strSql, strDaysReqd, strNewRowID, strSubTeamID, strSubActFirstID, strSubActEstimatedDt As String
        Dim dtEstimatedDt, dtStartEstimatedDt As Date
        Dim dtContextInfo, dtPOTeam, dtTnADtl, dtSubActDtl, dtActivityNotRepeat As DataTable
        Dim drPOTeam(), drItemRepeatActivity() As DataRow
        Dim IsSuccess, blnCanPlanOnHoliday, HasCommonActivityHistory, blnActivityNotRepeatinPOItem As Boolean
        Dim dblProdCapacity As Double
        blnActivityNotRepeatinPOItem = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~57")) > 0
        If IsDBNull(dtStartDate) Or IsDBNull(dtEndDate) Then Return False
        If CommonFxn.DateCheck.GetDatesDifference(dtStartDate, dtEndDate) < 0 Then
            dtEstimatedDt = dtEndDate : dtEndDate = dtStartDate : dtStartDate = dtEstimatedDt
        End If
        intDaysDifference = CommonFxn.DateCheck.GetDatesDifference(dtStartDate, dtEndDate)
        blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0

        ' ======== Check, if PO TnA can be generated =========================================================
        strSql = " Select POHdr.pRowID As POID, Convert(int, POHdr.POType) As POTypeID, POItemDtl.pRowID As POItemDtlRowID, " & _
            "   POHdr.Status As POStatus, POItemHdr.Status As POItemStatus, " & _
            "   ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) as TnAID, " & _
            "       ISNULL(TnAMst.ProdRoute,'') As TnADescr, ISNULL(TnAMst.CalenderDays,0) As TnADays, " & _
            " POHdr.OrderType, ISNULL(POHdr.CustomerID,'') as CustomerID, ISNULL(POHdr.VendorID,'') as VendorID, " & _
            " ISNULL(POHdr.SeasonID,'') as SeasonID, ISNULL(POHdr.MRTeam,'') as MRTeam, ISNULL(POHdr.QRID,'') as QRID, " & _
            " ISNULL(POHdr.LRID,'') as LRID, ISNULL(POHdr.QPAID,'') as QPAID, " & _
            " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, POItemDtl.EndDt as EndDt,  " & _
            " POItemDtl.ItemID, ISNULL(POItemDtl.ColorID,'') As ColorID, (POItemHdr.Qty*POItemDtl.QtySet) As OrderQty, " & _
            " ISNULL(gdProd.NumVal2,0) As IsColor, ISNULL(gdProd.NumVal3,0) As IsSize, " & _
            " (Select Count(*) From POTnA actTnA " & _
            "           Where actTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            "                   And actTnA.ActualDt is not Null And actTnA.recEnable = 1) As TnAActualDone," & _
            " (Select Count(*) From POTnA comTnA " & _
            "           Inner Join Comment c on c.ContextType='41' And c.ContextID = comTnA.pRowID " & _
            "           Where comTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasComments, " & _
            " (Select Count(*) From POTnA comTnA " & _
            "           Inner Join Enclosures c on c.ContextType='41' And c.ContextID = comTnA.pRowID " & _
            "           Where comTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasEncl, " & _
            " QRPlanned = (CASE WHEN POItemDtl.EndDt is null THEN 0 " & _
            "               ELSE (Select Count(*) From QRPOItemDtl qrDtl " & _
            "                       Where qrDtl.POItemDtlRowID = POItemDtl.pRowID) " & _
            "           END), " & _
            " (Select Count(*) From POTnA testTnA " & _
            "           Inner Join POTnATesting t on t.POTnARowID = testTnA.pRowID " & _
            "           Where testTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasTests, " & _
            " (Select Count(*) From POTnA subTnA " & _
            "           Inner Join POTnASubActDtl t on t.POTnAID = subTnA.pRowID " & _
            "           Where subTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasSubActLog, " & _
            " (Select Count(*) From POTnA chkTnA " & _
            "           Inner Join POTnACheckList t on t.POTnAID = chkTnA.pRowID " & _
            "           Where chkTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasCheckList, " & _
            " (Select Count(*) From POTnA prodTnA " & _
            "           Where prodTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            "                   And prodTnA.ProdQty > 0 And prodTnA.recEnable = 1) As TnAHaveProdLog," & _
            " ISNULL(dbo.GetPOTnAMessage(POItemDtl.pRowID, 0),'') As POTnAMessage, " & _
            " " & _
            " POItemDtl.StartDt, POItemDtl.EndDt "

        If CommonFxn.GetValidationValue(103) > 0 Then
            strSql &= ", IsTestReport = Case When Exists(Select 1 From TnAInspecRoute tm " & _
                "                                   Inner Join GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = tm.ActivityID " & _
                "                                       And gdActivity.numVal3 = 1 " & _
                "                                   Where tm.TnAHdrID = TnAMst.pRowID " & _
                "                                       ) Then 1 Else 0 End, "

            strSql &= " IsTestReportValid = Case When Exists( " & _
                "                        Select Max(ValidUpto) From POTnATesting TR1 " & _
                "                       Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "                       Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA1.ActivityID And gdActivity.numVal3 = 1 " & _
                "                       Inner Join GenMst gdCrActivity On gdCrActivity.pGenRowID = gdActivity.ChrVal3 And gdCrActivity.numVal3 = 1 " & _
                "                       Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "                       Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "                       Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "                       Where PO1.CustomerID = POHdr.CustomerID " & _
                "                           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'')", "") & _
                "                           And TR1.TestStatus <> 1 " & _
                "                           And Dtl1.ItemID =  POItemDtl.ItemID " & _
                "                       Having Max(ValidUpto) >= ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.DeliveryDt,ISNULL(POItemHdr.ConfirmDelDt,POItemDtl.EndDt)))) " & _
                "                       Then 1 Else 0 End "
        End If
        strSql &= " From POItemDtl " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            "       Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
            " Left Join ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID  " & _
            "       Left Join GenMst gdProd On gdProd.pGenRowID = DtlItm.ProdID And gdProd.GenID ='035' " & _
            " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,gdProd.ChrVal2)) " & _
            " Left join GenMst gdColor On gdColor.pGenRowID = POItemDtl.ColorID And gdColor.GenID = '010' " & _
            " Where POItemDtl.pRowID = '" & Trim(strPOItemDtlID) & "' " & _
            " Order by POItemDtl.pRowID "
        ds = CommonFxn.GetData(strSql)
        dtContextInfo = ds.Tables(0)

        If dtContextInfo.Rows.Count < 1 Then Return False
        If Trim(dtContextInfo.Rows(0).Item("POTnAMessage")) <> "" Then Return False

        If Val(dtContextInfo.Rows(0).Item("POStatus")) <> IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0, 70, 0) _
                Or Val(dtContextInfo.Rows(0).Item("POItemStatus")) <> 0 Then
            Return False
        End If

        If dtContextInfo.Rows(0).Item("TnAActualDone") > 0 _
                Or dtContextInfo.Rows(0).Item("TnAHasComments") > 0 _
                Or dtContextInfo.Rows(0).Item("TnAHasEncl") > 0 _
                Or dtContextInfo.Rows(0).Item("QRPlanned") > 0 _
                Or dtContextInfo.Rows(0).Item("TnAHasTests") > 0 _
                Or dtContextInfo.Rows(0).Item("TnAHasCheckList") > 0 _
                Or dtContextInfo.Rows(0).Item("TnAHasSubActLog") > 0 _
                Or dtContextInfo.Rows(0).Item("TnAHaveProdLog") > 0 Then Return False
        ' ----------------------------------------------------------------------------

        ' ======== Clear Old TnA, if any =====================================================================
        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            Return False
        End If

        ' -- Delete T n A ------------------------------------------------------------
        If Not DeletePOTnA(strPOItemDtlID) Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' ----------------------------------------------------------------------------
        ' ====================================================================================================

        ' ======== Generate TnA ==============================================================================
        ' -- Load Data ------------------------------------------------------------------
        ' -- Make TnA Master View ---------------------------
        strDaysReqd = IIf(intDaysDifference < dtContextInfo.Rows(0).Item("TnADays"), "StartsAfter", "DaysReqd")
        strView = " Select tm.ActivityID, tm.ActivityID1, tm." & strDaysReqd & " As DaysReqd, " & _
            " tm.StartsAfter As StartDays, tm.DaysReqd As EndDays, " & _
            " ISNULL(gdActivity.numVal3,0) As ActivityType, ISNULL(gdActivity.numVal6,0) As ActivityStage, ISNULL(gdActivity.numVal7,0) As IsCommonActivity, " & _
            " tm.NotRqdForRepeat, tm.ResponsibilityID, Convert(int, tm.JointResponsibilityID) As JointResponsibilityID " & _
            " From TnAInspecRoute tm " & _
            " Left Join GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = tm.ActivityID AND ISNULL(gdActivity.numVal6,0) >= -2 " & _
            " Where tm.TnAHdrID = '" & Trim(dtContextInfo.Rows(0).Item("TnAID")) & "' " & _
            "   " & IIf(dtContextInfo.Rows(0).Item("OrderType") = 1, "And tm.NotRqdForRepeat = 0", "") & " "
        ' ---------------------------------------------------


        ' Load Test Report if Expired for Repeat Order [Indian Inc]
        If CommonFxn.GetValidationValue(103) > 0 AndAlso dtContextInfo.Rows(0).Item("OrderType") = 1 AndAlso dtContextInfo.Rows(0).Item("IsTestReport") > 0 AndAlso dtContextInfo.Rows(0).Item("IsTestReportValid") = 0 Then
            ' Load Test Report Activity
            strView &= " UNION "
            strView &= " Select tm.ActivityID, tm.ActivityID1, tm." & strDaysReqd & " As DaysReqd, " & _
            " tm.StartsAfter As StartDays, tm.DaysReqd As EndDays, " & _
            " ISNULL(gdActivity.numVal3,0) As ActivityType, ISNULL(gdActivity.numVal6,0) As ActivityStage, ISNULL(gdActivity.numVal7,0) As IsCommonActivity, " & _
            " tm.NotRqdForRepeat, tm.ResponsibilityID, Convert(int, tm.JointResponsibilityID) As JointResponsibilityID " & _
            " From TnAInspecRoute tm " & _
            " Inner Join GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = tm.ActivityID AND ISNULL(gdActivity.numVal6,0) >= -2 And gdActivity.numVal3 = 1 " & _
            " Where tm.TnAHdrID = '" & Trim(dtContextInfo.Rows(0).Item("TnAID")) & "' " & _
            "   And tm.NotRqdForRepeat = 1 " & " "

            ' Load Activity Details where corresponding activity is Test Report
            strView &= " UNION "
            strView &= " Select tm.ActivityID, tm.ActivityID1, tm." & strDaysReqd & " As DaysReqd, " & _
            " tm.StartsAfter As StartDays, tm.DaysReqd As EndDays, " & _
            " ISNULL(gdActivity.numVal3,0) As ActivityType, ISNULL(gdActivity.numVal6,0) As ActivityStage, ISNULL(gdActivity.numVal7,0) As IsCommonActivity, " & _
            " tm.NotRqdForRepeat, tm.ResponsibilityID, Convert(int, tm.JointResponsibilityID) As JointResponsibilityID " & _
            " From TnAInspecRoute tm " & _
            " Inner Join GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = tm.ActivityID AND ISNULL(gdActivity.numVal6,0) >= -2 And gdActivity.chrVal3 <> '' And gdActivity.numVal3 <> 1 " & _
            " Inner Join GenMst gdCrActivity on gdCrActivity.GenID = '045' And gdCrActivity.pGenRowID = gdActivity.chrVal3 AND ISNULL(gdCrActivity.numVal6,0) >= -2 And gdCrActivity.numVal3 = 1 " & _
            " Where tm.TnAHdrID = '" & Trim(dtContextInfo.Rows(0).Item("TnAID")) & "' " & _
            "   And tm.NotRqdForRepeat = 1 " & " "
        End If

        ' -- Load TnA Template ------------------------------
        strSql = " Select ISNULL(tbl.ActivityID,'') As ActivityID, ISNULL(tbl.ActivityID1,'') As ActivityID1, " & _
            " tbl.ActivityType, tbl.ActivityStage, tbl.IsCommonActivity, " & _
            " Max(tbl.DaysReqd) As DaysReqd, Min(tbl.StartDays) As StartDays, Max(tbl.EndDays) As EndDays, " & _
            " Min(tbl.NotRqdForRepeat) As NotRqdForRepeat, Min(tbl.ResponsibilityID) As ResponsibilityID, " & _
            " Min(tbl.JointResponsibilityID) As JointResponsibilityID, " & _
            " Convert(datetime,null) As StartEstimatedDt, Convert(datetime,null) As EstimatedDt, " & _
            " Convert(datetime,null) As StartActualDt, Convert(datetime,null) As ActualDt, " & _
            " IsTestReport = (Case When ISNULL(gd.numVal3,0) in (1,7) Then 1 Else 0 End)," & _
            " TestValidUpto = (Case When ISNULL(gd.numVal3,0) in (1,7) " & _
                "                       Then (Select Max(ValidUpto) From POTnATesting TR1 " & _
                "                                       Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "                                       Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "                                       Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "                                       Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "                                       Where PO1.CustomerID = '" & dtContextInfo.Rows(0).Item("CustomerID") & "' " & _
                "                                           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = '" & dtContextInfo.Rows(0).Item("VendorID") & "' ", "") & _
                "                                           And TR1.TestStatus <> 1 " & _
                "                                           And Dtl1.ItemID =  '" & dtContextInfo.Rows(0).Item("ItemID") & "' " & _
                "                                           And PoTnA1.ActivityID = ISNULL(tbl.ActivityID,'')) " & _
                "                       Else Convert(datetime,null) End), " & _
            " Max((Case When ISNULL(gdCrActivity.numVal3, 0) = 1 Then 1 Else 0 End)) As IsGroupActivity " & _
            " From (" & strView & " ) tbl " & _
            " Left Join sysData22 gdItemType on gdItemType.GenID = '03' And gdItemType.MainID = tbl.ActivityID1 " & _
            " Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = tbl.ActivityID " & _
            " Left Join GenMst gdCrActivity On gdCrActivity.pGenRowID = gd.chrVal3 " & _
            " Where 1=1 " & _
            " Group by tbl.ActivityID, tbl.ActivityID1, tbl.ActivityType, tbl.ActivityStage, tbl.IsCommonActivity, ISNULL(gd.numVal3,0) " & _
            " Order by EndDays, StartDays, ActivityID, ActivityID1 "
        ' ---------------------------------------------------

        ' -- Get Calendar Days ------------------------------
        strSql &= "          " & Chr(253) & "            " & _
            " Select ISNULL(Max(DaysReqd),0) As DaysReqd From (" & strView & " ) tbl Where tbl.ActivityStage BETWEEN -2 AND 5 "
        ' ---------------------------------------------------

        ' -- Get Sub Activity Template ----------------------
        strSql &= "          " & Chr(253) & "            " & _
            " Select TnI.ActivityID, TnI.ActivityID1, TnI.ActivityDescr, gdAct.numVal3 AS ActivityTypeID, TnD.pRowID As TnAInspecRouteDtlRowID, " & _
            " sAct.SubID As SubActivityID, ISNULL(TnD.SubActivityDescr,ISNULL(uAct.SubDescr,sAct.SubDescr)) As SubActivityDescr, " & _
            " ISNULL(TnD.DaysReqd,ISNULL(uAct.NumVal2,sAct.NumVal2)) As DaysReqd, " & _
            " ISNULL(Convert(int,TnD.AssoTypeID),ISNULL(uAct.Priviledge,sAct.Priviledge)) As AssoTypeID, sAct.AddOnInfo " & _
            " From TnAInspecRoute TnI " & _
            " Inner Join GenMst gdAct on gdAct.GenID='045' And gdAct.pGenRowID = TnI.ActivityID " & _
            " Inner Join sysData22 sAct On sAct.GenID='46' And Convert(int, sAct.MainID) = gdAct.numVal3 " & _
            " Left Join userData22 uAct On uAct.GenID=sAct.GenID And uAct.MainID = sAct.MainID And uAct.SubID = sAct.SubID " & _
            " Left Join TnAInspecRouteDtl TnD on TnD.TnAActRowID = tnI.pRowID And TnD.SubActivityID = sAct.SubID " & _
            " Where TnI.TnAHdrID = '" & Trim(dtContextInfo.Rows(0).Item("TnAID")) & "' " & _
            "       And Substring(sAct.SubID,1,1) = '" & IIf(dtContextInfo.Rows(0).Item("POTypeID") > 50, "P", IIf(dtContextInfo.Rows(0).Item("POTypeID") > 20, "S", "C")) & "' " & _
            " Order by TnI.ActivityID, sAct.SubID "
        ' ---------------------------------------------------
        ds = CommonFxn.GetData(strSql)
        If ds.Tables(0).Rows.Count < 1 Then CommonFxn.ExecuteQuery("Rollback Tran") : Return False
        dtTnADtl = ds.Tables(0)
        intDaysReqd = ds.Tables(1).Rows(0).Item(0)
        dtSubActDtl = ds.Tables(2)
        dtPOTeam = GetPOTeamList(Trim(dtContextInfo.Rows(0).Item("POID")))
        ' -------------------------------------------------------------------------------

        '--Hide Production Route Repeated Activity in PO Item Wise--02May15
        If blnActivityNotRepeatinPOItem Then
            strSql = " Select Distinct POTnA.ActivityID from POTnA "
            strSql &= " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID "
            strSql &= " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID "
            strSql &= " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID "
            strSql &= "  Inner Join TnAInspecRoute on TNAHDRID='" & Trim(dtContextInfo.Rows(0).Item("TnAID")) & "' And TnAInspecRoute.ActivityID=POTnA.ActivityID "
            strSql &= " Where CONVERT(int,POHdr.Status) in (0,20,70) And POItemHdr.Status in (0,20)  And POHdr.pRowID='" & Trim(dtContextInfo.Rows(0).Item("POID")) & "' And Isnull(TnAInspecRoute.NotRqdForRepeat,0)=1 "
            strSql &= " And POItemDtl.ItemID ='" & Trim(dtContextInfo.Rows(0).Item("ItemID")) & "'  AND ISNULL(POItemDtl.ColorID,'') = '" & Trim(dtContextInfo.Rows(0).Item("ColorID")) & "' And POItemDtl.pRowID<>'" & Trim(dtContextInfo.Rows(0).Item("POItemDtlRowID")) & "' "
            ds = CommonFxn.GetData(strSql)
            dtActivityNotRepeat = ds.Tables(0)
        End If
        '--Hide Production Route Repeated Activity in PO Item Wise--02May15

        ' == Save TnA Details ===============================================================================
        For intloop = 0 To dtTnADtl.Rows.Count - 1
            dtEstimatedDt = dtStartDate
            dtStartEstimatedDt = dtStartDate
            HasCommonActivityHistory = False

            '--Hide Production Route Repeated Activity in PO Item Wise--02May15
            If blnActivityNotRepeatinPOItem Then
                drItemRepeatActivity = dtActivityNotRepeat.Select("ActivityID = '" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) & "' ")
                If drItemRepeatActivity.Length > 0 Then Continue For
            End If
            '--Hide Production Route Repeated Activity in PO Item Wise--02May15


            ' -- Check Activity History, If Common Activity ---------------------------------
            If Val(dtTnADtl.Rows(intloop).Item("IsCommonActivity")) > 0 Then
                strSql = " Select MIN(StartEstimatedDt) As StartEstimatedDt, MIN(EstimatedDt) As EstimatedDt, " & _
                    "   MAX(StartActualDt) As StartActualDt, MAX(ActualDt) As ActualDt " & _
                    " From POTnA " & _
                    " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    " Where CONVERT(int,POHdr.Status) in (0,20,70) And POItemHdr.Status in (0,20) " & _
                    "   AND POHdr.CustomerID = '" & Trim(dtContextInfo.Rows(0).Item("CustomerID")) & "' " & _
                    "   AND POHdr.VendorID = '" & Trim(dtContextInfo.Rows(0).Item("VendorID")) & "' " & _
                    "   AND POTnA.ActivityID = '" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) & "' " & _
                    "   AND POItemDtl.ItemID = '" & Trim(dtContextInfo.Rows(0).Item("ItemID")) & "' " & _
                    "   AND ISNULL(POItemDtl.ColorID,'') = '" & Trim(dtContextInfo.Rows(0).Item("ColorID")) & "' "
                If Trim(dtContextInfo.Rows(0).Item("SeasonID")) <> "" Then
                    strSql &= "   AND ISNULL(POHdr.SeasonID,'') = '" & Trim(dtContextInfo.Rows(0).Item("SeasonID")) & "' "
                ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("ConfirmDelDt")) Then
                    strSql &= "   AND ABS(DATEDIFF(dd,POItemHdr.ConfirmDelDt,'" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ConfirmDelDt"), 0) & "')) <= 30 "
                End If
                ds = CommonFxn.GetData(strSql)
                If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 AndAlso Not IsDBNull(ds.Tables(0).Rows(0).Item("EstimatedDt")) Then
                    If Not IsDBNull(ds.Tables(0).Rows(0).Item("StartEstimatedDt")) Then
                        dtTnADtl.Rows(intloop).Item("StartEstimatedDt") = ds.Tables(0).Rows(0).Item("StartEstimatedDt")
                    End If
                    dtTnADtl.Rows(intloop).Item("EstimatedDt") = ds.Tables(0).Rows(0).Item("EstimatedDt")
                    If Not IsDBNull(ds.Tables(0).Rows(0).Item("StartActualDt")) Then
                        dtTnADtl.Rows(intloop).Item("StartActualDt") = ds.Tables(0).Rows(0).Item("StartActualDt")
                    End If
                    If Not IsDBNull(ds.Tables(0).Rows(0).Item("ActualDt")) Then
                        dtTnADtl.Rows(intloop).Item("ActualDt") = ds.Tables(0).Rows(0).Item("ActualDt")
                    End If
                    HasCommonActivityHistory = True
                End If
            End If
            ' -------------------------------------------------------------------------------

            ' -- Calculate Target Date(s) ---------------------------------------------------
            If Not HasCommonActivityHistory Then
                If Val(dtTnADtl.Rows(intloop).Item("ActivityType")) <= 1 Or Trim(dtTnADtl.Rows(intloop).Item("ActivityID1")) <> "" Then
                    intAddDays = dtTnADtl.Rows(intloop).Item("DaysReqd")
                    intExtraDays = (intDaysDifference - intDaysReqd)
                    intExtraDays = (intExtraDays * intAddDays) / IIf(intDaysReqd <= 0, 1, intDaysReqd)
                    intAddDays += intExtraDays

                    dtTnADtl.Rows(intloop).Item("EstimatedDt") = dtEstimatedDt.AddDays(intAddDays)
                    If Not blnCanPlanOnHoliday Then dtTnADtl.Rows(intloop).Item("EstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(intloop).Item("EstimatedDt"), -1)
                    dtTnADtl.Rows(intloop).Item("StartEstimatedDt") = dtTnADtl.Rows(intloop).Item("EstimatedDt")
                Else
                    intAddDays = dtTnADtl.Rows(intloop).Item("StartDays")
                    intExtraDays = (intDaysDifference - intDaysReqd)
                    intExtraDays = (intExtraDays * intAddDays) / IIf(intDaysReqd <= 0, 1, intDaysReqd)
                    intAddDays += intExtraDays

                    dtTnADtl.Rows(intloop).Item("StartEstimatedDt") = dtStartEstimatedDt.AddDays(intAddDays)
                    If Not blnCanPlanOnHoliday Then dtTnADtl.Rows(intloop).Item("StartEstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(intloop).Item("StartEstimatedDt"), -1)

                    intAddDays = dtTnADtl.Rows(intloop).Item("EndDays")
                    intExtraDays = (intDaysDifference - intDaysReqd)
                    intExtraDays = (intExtraDays * intAddDays) / IIf(intDaysReqd <= 0, 1, intDaysReqd)
                    intAddDays += intExtraDays

                    dtTnADtl.Rows(intloop).Item("EstimatedDt") = dtEstimatedDt.AddDays(intAddDays)
                    If Not blnCanPlanOnHoliday Then dtTnADtl.Rows(intloop).Item("EstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(intloop).Item("EstimatedDt"), -1)
                End If
            End If
            ' -------------------------------------------------------------------------------

            ' -- Get Production Capacity from Item Costsheet --------------------------------
            dblProdCapacity = 0
            If dtTnADtl.Rows(intloop).Item("ActivityType") = 3 Then
                dblProdCapacity = Val(FrontObject.RetrieveInfo("Itemcostsheet", _
                    "ComponentType = 2 And ItemID = '" & Trim(dtContextInfo.Rows(0).Item("ItemID")) & "' " _
                        & " And ComponentID = '" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) & "'", _
                    "numVal1"))
            End If
            ' -------------------------------------------------------------------------------

            ' -- Get Sub-Activity, if Applicable --------------------------------------------
            strSubActFirstID = "" : strSubActEstimatedDt = ""
            If InStr("__5__6__7__8__", "_" & Format(dtTnADtl.Rows(intloop).Item("ActivityType"), "0") & "_") > 0 Then
                GetFirstSubActivity(dtTnADtl.Rows(intloop), dtSubActDtl, strSubActFirstID, strSubActEstimatedDt)
                If Trim(strSubActFirstID) <> "" AndAlso Trim(strSubActEstimatedDt) = "" Then
                    If Not IsDBNull(dtTnADtl.Rows(intloop).Item("StartEstimatedDt")) Then
                        strSubActEstimatedDt = CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("StartEstimatedDt"))
                    Else
                        strSubActEstimatedDt = CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("EstimatedDt"))
                    End If
                End If
            End If
            ' -------------------------------------------------------------------------------

            ' -- Identify Team / Responsibility ---------------------------------------------
            drPOTeam = dtPOTeam.Select("TeamTypeID = '" & Trim(dtTnADtl.Rows(intloop).Item("ResponsibilityID")) & "'")
            If drPOTeam.Length > 0 Then
                strSubTeamID = Trim(drPOTeam(0).Item("TeamID"))
            Else : strSubTeamID = Trim(dtContextInfo.Rows(0).Item("MRTeam"))
            End If
            ' -------------------------------------------------------------------------------

            ' -- Generate Secondary TnA, i.e., for BOM --------------------------------------
            If Trim(dtTnADtl.Rows(intloop).Item("ActivityID1")) <> "" Then
                IsSuccess = GenerateTnAForItemType(dtContextInfo.Rows(0), dtTnADtl.Rows(intloop), dtPOTeam)
                IsSuccess = False
            Else : IsSuccess = True
            End If
            ' -------------------------------------------------------------------------------

            ' Set ActualDt = EstimatedDt for Test Report Activity if Valid, Added by Mohit on 20 Jun 2015 for Indian Inc
            If CommonFxn.GetValidationValue(22) > 0 AndAlso (Val(dtTnADtl.Rows(intloop).Item("IsTestReport")) = 1) AndAlso Not IsDBNull(dtTnADtl.Rows(intloop).Item("TestValidUpto")) Then
                Dim intTestValid As Integer = -1
                ' -- Check Test Report Status -----------------------------------
                If Not IsDBNull(dtContextInfo.Rows(0).Item("ExtendedDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(intloop).Item("TestValidUpto"), dtContextInfo.Rows(0).Item("ExtendedDt"))
                ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("DeliveryDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(intloop).Item("TestValidUpto"), dtContextInfo.Rows(0).Item("DeliveryDt"))
                ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("ConfirmDelDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(intloop).Item("TestValidUpto"), dtContextInfo.Rows(0).Item("ConfirmDelDt"))
                ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("EndDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(intloop).Item("TestValidUpto"), dtContextInfo.Rows(0).Item("EndDt"))
                Else : intTestValid = 1
                End If
                intTestValid = IIf(intTestValid > 0, -1, IIf(intTestValid < 0, 1, 0))
                ' ---------------------------------------------------------------
                If intTestValid >= 0 Then
                    dtTnADtl.Rows(intloop).Item("ActualDt") = dtTnADtl.Rows(intloop).Item("EstimatedDt")
                    dtTnADtl.Rows(intloop).Item("StartActualDt") = dtTnADtl.Rows(intloop).Item("EstimatedDt")
                End If
            End If

            ' -- Save TnA Details -----------------------------------------------------------
            If IsSuccess Then
                strNewRowID = CommonFxn.GenerateNewID("POTnA")
                strSql = " INSERT INTO POTNA (pRowID, LocID, POItemDtlRowID, NotRqd, ItemType, MaterialID, ActivityID, " & _
                    " StartsysEstimated, sysEstimated, StartEstimatedDt, EstimatedDt, StartActualDt, ActualDt, " & _
                    " SubTeamType, SubTeamID, JointResponsibilityID, SubActDueID, SubActEstimatedDt, ProdCapacity, " & _
                    " recEnable, recDirty, recUser) " & _
                    " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strPOItemDtlID & "', 0, " & _
                    " " & IIf(Trim(dtTnADtl.Rows(intloop).Item("ActivityID1")) = "", "null", "'" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID1")) & "'") & ", " & _
                    " null, " & _
                    " " & IIf(Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) = "", "null", "'" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) & "'") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("StartEstimatedDt"), 1), 1) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("EstimatedDt"), 1), 1) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("StartEstimatedDt"), 1), 1) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("EstimatedDt"), 1), 1) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("StartActualDt"), 1), 1) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("ActualDt"), 1), 1) & ", " & _
                    " '" & Trim(dtTnADtl.Rows(intloop).Item("ResponsibilityID")) & "', " & _
                    " " & IIf(Trim(strSubTeamID) = "", "null", "'" & Trim(strSubTeamID) & "'") & ", " & _
                    " '" & Format(dtTnADtl.Rows(intloop).Item("JointResponsibilityID"), "00") & "', " & _
                    " " & IIf(Trim(strSubActFirstID) = "", "NULL", "'" & Trim(strSubActFirstID) & "'") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(strSubActEstimatedDt, 1) & ", " & _
                    " " & dblProdCapacity & ", " & _
                    " 1, 1, '" & CommonFxn.User.ID & "') "

                If CommonFxn.ExecuteQuery(strSql) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return False
                End If
            End If
            ' -------------------------------------------------------------------------------
        Next

        ' Set not applicable for grouping activity if test report valid for Indian Inc, 15 Jun 2017
        If CommonFxn.GetValidationValue(22) > 0 Then
            strSql = "" & _
                " If Exists(Select * From POTnA " & _
                "           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.GenID = '045' And gdActivity.numVal3 = 1 " & _
                "               And POTnA.ActualDt IS NOT NULL " & _
                "           Where POItemDtlRowID = '" & strPOItemDtlID & "')" & _
                " Begin " & _
                "   Update POTnA Set recEnable = 0, recDt = getDate(), Remarks = 'Test Report Valid.' " & _
                "   From POTnA " & _
                "   Inner Join GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.chrVal3 <> '' And gdActivity.numVal3 <> 1" & _
                "   Inner Join GenMst gdCrActivity on gdCrActivity.GenID = '045' And gdCrActivity.pGenRowID = gdActivity.chrVal3 And gdCrActivity.numVal3 = 1 " & _
                "   Where POTnA.POItemDtlRowID = '" & strPOItemDtlID & "'" & _
                " End "
            If CommonFxn.ExecuteQuery(strSql) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
        End If

        ' ===================================================================================================

        ' --- Update Start & End Dates to PO Item Detail --------------------------------
        strSql = " Update POItemDtl set " & _
            " StartDt = '" & Format(dtStartDate, "dd-MMM-yyyy") & "', " & _
            " EndDt = '" & Format(dtEndDate, "dd-MMM-yyyy") & "', " & _
            " TnAAddDt = getdate(), " & _
            " recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
            " Where pRowID = '" & strPOItemDtlID & "' "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        UpdatePOItemProductionQty(strPOItemDtlID)
        ' -------------------------------------------------------------------------------
        CommonFxn.ExecuteQuery("Commit Tran")
        ' ====================================================================================================
        Return True
    End Function

    Public Function GenerateTestReportRelatedActivity(ByVal strPOItemDtlID As String, ByVal dtStartDate As Object, ByVal dtEndDate As Object) As Boolean
        Dim intloop, intDaysDifference, intDaysReqd, intAddDays, intExtraDays As Integer
        Dim strView, strSql, strDaysReqd, strNewRowID, strSubTeamID, strSubActFirstID, strSubActEstimatedDt As String
        Dim dtEstimatedDt, dtStartEstimatedDt As Date
        Dim dtContextInfo, dtPOTeam, dtTnADtl, dtSubActDtl, dtActivityNotRepeat As DataTable
        Dim drPOTeam(), drItemRepeatActivity() As DataRow
        Dim IsSuccess, blnCanPlanOnHoliday, HasCommonActivityHistory, blnActivityNotRepeatinPOItem As Boolean
        Dim dblProdCapacity As Double
        blnActivityNotRepeatinPOItem = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~57")) > 0
        If IsDBNull(dtStartDate) Or IsDBNull(dtEndDate) Then Return False
        If CommonFxn.DateCheck.GetDatesDifference(dtStartDate, dtEndDate) < 0 Then
            dtEstimatedDt = dtEndDate : dtEndDate = dtStartDate : dtStartDate = dtEstimatedDt
        End If
        intDaysDifference = CommonFxn.DateCheck.GetDatesDifference(dtStartDate, dtEndDate)
        blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0

        ' ======== Check, if PO TnA can be generated =========================================================
        strSql = " Select POHdr.pRowID As POID, Convert(int, POHdr.POType) As POTypeID, POItemDtl.pRowID As POItemDtlRowID, " & _
            "   POHdr.Status As POStatus, POItemHdr.Status As POItemStatus, " & _
            "   ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) as TnAID, " & _
            "       ISNULL(TnAMst.ProdRoute,'') As TnADescr, ISNULL(TnAMst.CalenderDays,0) As TnADays, " & _
            " POHdr.OrderType, ISNULL(POHdr.CustomerID,'') as CustomerID, ISNULL(POHdr.VendorID,'') as VendorID, " & _
            " ISNULL(POHdr.SeasonID,'') as SeasonID, ISNULL(POHdr.MRTeam,'') as MRTeam, ISNULL(POHdr.QRID,'') as QRID, " & _
            " ISNULL(POHdr.LRID,'') as LRID, ISNULL(POHdr.QPAID,'') as QPAID, " & _
            " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, POItemDtl.EndDt as EndDt,  " & _
            " POItemDtl.ItemID, ISNULL(POItemDtl.ColorID,'') As ColorID, (POItemHdr.Qty*POItemDtl.QtySet) As OrderQty, " & _
            " ISNULL(gdProd.NumVal2,0) As IsColor, ISNULL(gdProd.NumVal3,0) As IsSize, " & _
            " (Select Count(*) From POTnA actTnA " & _
            "           Where actTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            "                   And actTnA.ActualDt is not Null And actTnA.recEnable = 1) As TnAActualDone," & _
            " /*(Select Count(*) From POTnA comTnA " & _
            "           Inner Join Comment c on c.ContextType='41' And c.ContextID = comTnA.pRowID " & _
            "           Where comTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasComments, " & _
            " (Select Count(*) From POTnA comTnA " & _
            "           Inner Join Enclosures c on c.ContextType='41' And c.ContextID = comTnA.pRowID " & _
            "           Where comTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasEncl, " & _
            " QRPlanned = (CASE WHEN POItemDtl.EndDt is null THEN 0 " & _
            "               ELSE (Select Count(*) From QRPOItemDtl qrDtl " & _
            "                       Where qrDtl.POItemDtlRowID = POItemDtl.pRowID) " & _
            "           END), " & _
            " (Select Count(*) From POTnA testTnA " & _
            "           Inner Join POTnATesting t on t.POTnARowID = testTnA.pRowID " & _
            "           Where testTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasTests, " & _
            " (Select Count(*) From POTnA subTnA " & _
            "           Inner Join POTnASubActDtl t on t.POTnAID = subTnA.pRowID " & _
            "           Where subTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasSubActLog," & _
            " (Select Count(*) From POTnA chkTnA " & _
            "           Inner Join POTnACheckList t on t.POTnAID = chkTnA.pRowID " & _
            "           Where chkTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasCheckList, " & _
            " (Select Count(*) From POTnA prodTnA " & _
            "           Where prodTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            "                   And prodTnA.ProdQty > 0 And prodTnA.recEnable = 1) As TnAHaveProdLog,*/ " & _
            " ISNULL(dbo.GetPOTnAMessage(POItemDtl.pRowID, 0),'') As POTnAMessage, " & _
            " " & _
            " POItemDtl.StartDt, POItemDtl.EndDt "

        If CommonFxn.GetValidationValue(103) > 0 Then
            strSql &= ", IsTestReport = Case When Exists(Select 1 From TnAInspecRoute tm " & _
                "                                   Inner Join GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = tm.ActivityID " & _
                "                                       And gdActivity.numVal3 = 1 " & _
                "                                   Where tm.TnAHdrID = TnAMst.pRowID " & _
                "                                       ) Then 1 Else 0 End, "

            strSql &= " IsTestReportValid = Case When Exists( " & _
                "                        Select Max(ValidUpto) From POTnATesting TR1 " & _
                "                       Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "                       Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA1.ActivityID And gdActivity.numVal3 = 1 " & _
                "                       Inner Join GenMst gdCrActivity On gdCrActivity.pGenRowID = gdActivity.ChrVal3 And gdCrActivity.numVal3 = 1 " & _
                "                       Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "                       Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "                       Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "                       Where PO1.CustomerID = POHdr.CustomerID " & _
                "                           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'')", "") & _
                "                           And TR1.TestStatus <> 1 " & _
                "                           And Dtl1.ItemID =  POItemDtl.ItemID " & _
                "                       Having Max(ValidUpto) >= ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.DeliveryDt,ISNULL(POItemHdr.ConfirmDelDt,POItemDtl.EndDt)))) " & _
                "                       Then 1 Else 0 End "
        End If
        strSql &= " From POItemDtl " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            "       Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
            " Left Join ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID  " & _
            "       Left Join GenMst gdProd On gdProd.pGenRowID = DtlItm.ProdID And gdProd.GenID ='035' " & _
            " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,gdProd.ChrVal2)) " & _
            " Left join GenMst gdColor On gdColor.pGenRowID = POItemDtl.ColorID And gdColor.GenID = '010' " & _
            " Where POItemDtl.pRowID = '" & Trim(strPOItemDtlID) & "' " & _
            " Order by POItemDtl.pRowID "
        ds = CommonFxn.GetData(strSql)
        dtContextInfo = ds.Tables(0)

        If dtContextInfo.Rows.Count < 1 Then Return False
        If Trim(dtContextInfo.Rows(0).Item("POTnAMessage")) <> "" Then Return False

        If Val(dtContextInfo.Rows(0).Item("POStatus")) <> IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0, 70, 0) _
                Or Val(dtContextInfo.Rows(0).Item("POItemStatus")) <> 0 Then
            Return False
        End If

        ' ======== Clear Old TnA, if any =====================================================================
        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            Return False
        End If
        ' ====================================================================================================

        ' ======== Generate TnA ==============================================================================
        ' -- Load Data ------------------------------------------------------------------
        ' -- Make TnA Master View ---------------------------
        strDaysReqd = IIf(intDaysDifference < dtContextInfo.Rows(0).Item("TnADays"), "StartsAfter", "DaysReqd")

        ' Load Test Report if Expired for Repeat Order [Indian Inc]
        If CommonFxn.GetValidationValue(103) > 0 AndAlso dtContextInfo.Rows(0).Item("OrderType") = 1 AndAlso dtContextInfo.Rows(0).Item("IsTestReport") > 0 AndAlso dtContextInfo.Rows(0).Item("IsTestReportValid") = 0 Then
            ' Load Activity Details where corresponding activity is Test Report
            strView = " "
            strView &= " Select tm.ActivityID, tm.ActivityID1, tm." & strDaysReqd & " As DaysReqd, " & _
            " tm.StartsAfter As StartDays, tm.DaysReqd As EndDays, " & _
            " ISNULL(gdActivity.numVal3,0) As ActivityType, ISNULL(gdActivity.numVal6,0) As ActivityStage, ISNULL(gdActivity.numVal7,0) As IsCommonActivity, " & _
            " tm.NotRqdForRepeat, tm.ResponsibilityID, Convert(int, tm.JointResponsibilityID) As JointResponsibilityID " & _
            " From TnAInspecRoute tm " & _
            " Inner Join GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = tm.ActivityID AND ISNULL(gdActivity.numVal6,0) >= -2 And gdActivity.chrVal3 <> '' And gdActivity.numVal3 <> 1 " & _
            " Inner Join GenMst gdCrActivity on gdCrActivity.GenID = '045' And gdCrActivity.pGenRowID = gdActivity.chrVal3 AND ISNULL(gdCrActivity.numVal6,0) >= -2 And gdCrActivity.numVal3 = 1 " & _
            " Where tm.TnAHdrID = '" & Trim(dtContextInfo.Rows(0).Item("TnAID")) & "' " & _
            "   And tm.NotRqdForRepeat = 1 " & " "
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return True
        End If

        ' -- Load TnA Template ------------------------------
        strSql = " Select ISNULL(tbl.ActivityID,'') As ActivityID, ISNULL(tbl.ActivityID1,'') As ActivityID1, " & _
            " tbl.ActivityType, tbl.ActivityStage, tbl.IsCommonActivity, " & _
            " Max(tbl.DaysReqd) As DaysReqd, Min(tbl.StartDays) As StartDays, Max(tbl.EndDays) As EndDays, " & _
            " Min(tbl.NotRqdForRepeat) As NotRqdForRepeat, Min(tbl.ResponsibilityID) As ResponsibilityID, " & _
            " Min(tbl.JointResponsibilityID) As JointResponsibilityID, " & _
            " Convert(datetime,null) As StartEstimatedDt, Convert(datetime,null) As EstimatedDt, " & _
            " Convert(datetime,null) As StartActualDt, Convert(datetime,null) As ActualDt, " & _
            " IsTestReport = (Case When ISNULL(gd.numVal3,0) in (1,7) Then 1 Else 0 End)," & _
            " TestValidUpto = (Case When ISNULL(gd.numVal3,0) in (1,7) " & _
                "                       Then (Select Max(ValidUpto) From POTnATesting TR1 " & _
                "                                       Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "                                       Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "                                       Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "                                       Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "                                       Where PO1.CustomerID = '" & dtContextInfo.Rows(0).Item("CustomerID") & "' " & _
                "                                           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = '" & dtContextInfo.Rows(0).Item("VendorID") & "' ", "") & _
                "                                           And TR1.TestStatus <> 1 " & _
                "                                           And Dtl1.ItemID =  '" & dtContextInfo.Rows(0).Item("ItemID") & "' " & _
                "                                           And PoTnA1.ActivityID = ISNULL(tbl.ActivityID,'')) " & _
                "                       Else Convert(datetime,null) End), " & _
            " Max((Case When ISNULL(gdCrActivity.numVal3, 0) = 1 Then 1 Else 0 End)) As IsGroupActivity " & _
            " From (" & strView & " ) tbl " & _
            " Left Join sysData22 gdItemType on gdItemType.GenID = '03' And gdItemType.MainID = tbl.ActivityID1 " & _
            " Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = tbl.ActivityID " & _
            " Left Join GenMst gdCrActivity On gdCrActivity.pGenRowID = gd.chrVal3 " & _
            " Where 1=1 " & _
            " Group by tbl.ActivityID, tbl.ActivityID1, tbl.ActivityType, tbl.ActivityStage, tbl.IsCommonActivity, ISNULL(gd.numVal3,0) " & _
            " Order by EndDays, StartDays, ActivityID, ActivityID1 "
        ' ---------------------------------------------------

        ' -- Get Calendar Days ------------------------------
        strSql &= "          " & Chr(253) & "            " & _
            " Select ISNULL(Max(DaysReqd),0) As DaysReqd From (" & strView & " ) tbl Where tbl.ActivityStage BETWEEN -2 AND 5 "
        ' ---------------------------------------------------

        ' -- Get Sub Activity Template ----------------------
        strSql &= "          " & Chr(253) & "            " & _
            " Select TnI.ActivityID, TnI.ActivityID1, TnI.ActivityDescr, gdAct.numVal3 AS ActivityTypeID, TnD.pRowID As TnAInspecRouteDtlRowID, " & _
            " sAct.SubID As SubActivityID, ISNULL(TnD.SubActivityDescr,ISNULL(uAct.SubDescr,sAct.SubDescr)) As SubActivityDescr, " & _
            " ISNULL(TnD.DaysReqd,ISNULL(uAct.NumVal2,sAct.NumVal2)) As DaysReqd, " & _
            " ISNULL(Convert(int,TnD.AssoTypeID),ISNULL(uAct.Priviledge,sAct.Priviledge)) As AssoTypeID, sAct.AddOnInfo " & _
            " From TnAInspecRoute TnI " & _
            " Inner Join GenMst gdAct on gdAct.GenID='045' And gdAct.pGenRowID = TnI.ActivityID " & _
            " Inner Join sysData22 sAct On sAct.GenID='46' And Convert(int, sAct.MainID) = gdAct.numVal3 " & _
            " Left Join userData22 uAct On uAct.GenID=sAct.GenID And uAct.MainID = sAct.MainID And uAct.SubID = sAct.SubID " & _
            " Left Join TnAInspecRouteDtl TnD on TnD.TnAActRowID = tnI.pRowID And TnD.SubActivityID = sAct.SubID " & _
            " Where TnI.TnAHdrID = '" & Trim(dtContextInfo.Rows(0).Item("TnAID")) & "' " & _
            "       And Substring(sAct.SubID,1,1) = '" & IIf(dtContextInfo.Rows(0).Item("POTypeID") > 50, "P", IIf(dtContextInfo.Rows(0).Item("POTypeID") > 20, "S", "C")) & "' " & _
            " Order by TnI.ActivityID, sAct.SubID "
        ' ---------------------------------------------------
        ds = CommonFxn.GetData(strSql)
        If ds.Tables(0).Rows.Count < 1 Then CommonFxn.ExecuteQuery("Commit Tran") : Return False
        dtTnADtl = ds.Tables(0)
        intDaysReqd = ds.Tables(1).Rows(0).Item(0)
        dtSubActDtl = ds.Tables(2)
        dtPOTeam = GetPOTeamList(Trim(dtContextInfo.Rows(0).Item("POID")))
        ' -------------------------------------------------------------------------------

        '--Hide Production Route Repeated Activity in PO Item Wise--02May15
        If blnActivityNotRepeatinPOItem Then
            strSql = " Select Distinct POTnA.ActivityID from POTnA "
            strSql &= " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID "
            strSql &= " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID "
            strSql &= " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID "
            strSql &= "  Inner Join TnAInspecRoute on TNAHDRID='" & Trim(dtContextInfo.Rows(0).Item("TnAID")) & "' And TnAInspecRoute.ActivityID=POTnA.ActivityID "
            strSql &= " Where CONVERT(int,POHdr.Status) in (0,20,70) And POItemHdr.Status in (0,20)  And POHdr.pRowID='" & Trim(dtContextInfo.Rows(0).Item("POID")) & "' And Isnull(TnAInspecRoute.NotRqdForRepeat,0)=1 "
            strSql &= " And POItemDtl.ItemID ='" & Trim(dtContextInfo.Rows(0).Item("ItemID")) & "'  AND ISNULL(POItemDtl.ColorID,'') = '" & Trim(dtContextInfo.Rows(0).Item("ColorID")) & "' And POItemDtl.pRowID<>'" & Trim(dtContextInfo.Rows(0).Item("POItemDtlRowID")) & "' "
            ds = CommonFxn.GetData(strSql)
            dtActivityNotRepeat = ds.Tables(0)
        End If
        '--Hide Production Route Repeated Activity in PO Item Wise--02May15

        ' == Save TnA Details ===============================================================================
        For intloop = 0 To dtTnADtl.Rows.Count - 1
            dtEstimatedDt = dtStartDate
            dtStartEstimatedDt = dtStartDate
            HasCommonActivityHistory = False

            '--Hide Production Route Repeated Activity in PO Item Wise--02May15
            If blnActivityNotRepeatinPOItem Then
                drItemRepeatActivity = dtActivityNotRepeat.Select("ActivityID = '" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) & "' ")
                If drItemRepeatActivity.Length > 0 Then Continue For
            End If
            '--Hide Production Route Repeated Activity in PO Item Wise--02May15


            ' -- Check Activity History, If Common Activity ---------------------------------
            If Val(dtTnADtl.Rows(intloop).Item("IsCommonActivity")) > 0 Then
                strSql = " Select MIN(StartEstimatedDt) As StartEstimatedDt, MIN(EstimatedDt) As EstimatedDt, " & _
                    "   MAX(StartActualDt) As StartActualDt, MAX(ActualDt) As ActualDt " & _
                    " From POTnA " & _
                    " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    " Where CONVERT(int,POHdr.Status) in (0,20,70) And POItemHdr.Status in (0,20) " & _
                    "   AND POHdr.CustomerID = '" & Trim(dtContextInfo.Rows(0).Item("CustomerID")) & "' " & _
                    "   AND POHdr.VendorID = '" & Trim(dtContextInfo.Rows(0).Item("VendorID")) & "' " & _
                    "   AND POTnA.ActivityID = '" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) & "' " & _
                    "   AND POItemDtl.ItemID = '" & Trim(dtContextInfo.Rows(0).Item("ItemID")) & "' " & _
                    "   AND ISNULL(POItemDtl.ColorID,'') = '" & Trim(dtContextInfo.Rows(0).Item("ColorID")) & "' "
                If Trim(dtContextInfo.Rows(0).Item("SeasonID")) <> "" Then
                    strSql &= "   AND ISNULL(POHdr.SeasonID,'') = '" & Trim(dtContextInfo.Rows(0).Item("SeasonID")) & "' "
                ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("ConfirmDelDt")) Then
                    strSql &= "   AND ABS(DATEDIFF(dd,POItemHdr.ConfirmDelDt,'" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ConfirmDelDt"), 0) & "')) <= 30 "
                End If
                ds = CommonFxn.GetData(strSql)
                If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 AndAlso Not IsDBNull(ds.Tables(0).Rows(0).Item("EstimatedDt")) Then
                    If Not IsDBNull(ds.Tables(0).Rows(0).Item("StartEstimatedDt")) Then
                        dtTnADtl.Rows(intloop).Item("StartEstimatedDt") = ds.Tables(0).Rows(0).Item("StartEstimatedDt")
                    End If
                    dtTnADtl.Rows(intloop).Item("EstimatedDt") = ds.Tables(0).Rows(0).Item("EstimatedDt")
                    If Not IsDBNull(ds.Tables(0).Rows(0).Item("StartActualDt")) Then
                        dtTnADtl.Rows(intloop).Item("StartActualDt") = ds.Tables(0).Rows(0).Item("StartActualDt")
                    End If
                    If Not IsDBNull(ds.Tables(0).Rows(0).Item("ActualDt")) Then
                        dtTnADtl.Rows(intloop).Item("ActualDt") = ds.Tables(0).Rows(0).Item("ActualDt")
                    End If
                    HasCommonActivityHistory = True
                End If
            End If
            ' -------------------------------------------------------------------------------

            ' -- Calculate Target Date(s) ---------------------------------------------------
            If Not HasCommonActivityHistory Then
                If Val(dtTnADtl.Rows(intloop).Item("ActivityType")) <= 1 Or Trim(dtTnADtl.Rows(intloop).Item("ActivityID1")) <> "" Then
                    intAddDays = dtTnADtl.Rows(intloop).Item("DaysReqd")
                    intExtraDays = (intDaysDifference - intDaysReqd)
                    intExtraDays = (intExtraDays * intAddDays) / IIf(intDaysReqd <= 0, 1, intDaysReqd)
                    intAddDays += intExtraDays

                    dtTnADtl.Rows(intloop).Item("EstimatedDt") = dtEstimatedDt.AddDays(intAddDays)
                    If Not blnCanPlanOnHoliday Then dtTnADtl.Rows(intloop).Item("EstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(intloop).Item("EstimatedDt"), -1)
                    dtTnADtl.Rows(intloop).Item("StartEstimatedDt") = dtTnADtl.Rows(intloop).Item("EstimatedDt")
                Else
                    intAddDays = dtTnADtl.Rows(intloop).Item("StartDays")
                    intExtraDays = (intDaysDifference - intDaysReqd)
                    intExtraDays = (intExtraDays * intAddDays) / IIf(intDaysReqd <= 0, 1, intDaysReqd)
                    intAddDays += intExtraDays

                    dtTnADtl.Rows(intloop).Item("StartEstimatedDt") = dtStartEstimatedDt.AddDays(intAddDays)
                    If Not blnCanPlanOnHoliday Then dtTnADtl.Rows(intloop).Item("StartEstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(intloop).Item("StartEstimatedDt"), -1)

                    intAddDays = dtTnADtl.Rows(intloop).Item("EndDays")
                    intExtraDays = (intDaysDifference - intDaysReqd)
                    intExtraDays = (intExtraDays * intAddDays) / IIf(intDaysReqd <= 0, 1, intDaysReqd)
                    intAddDays += intExtraDays

                    dtTnADtl.Rows(intloop).Item("EstimatedDt") = dtEstimatedDt.AddDays(intAddDays)
                    If Not blnCanPlanOnHoliday Then dtTnADtl.Rows(intloop).Item("EstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(intloop).Item("EstimatedDt"), -1)
                End If
            End If
            ' -------------------------------------------------------------------------------

            ' -- Get Production Capacity from Item Costsheet --------------------------------
            dblProdCapacity = 0
            If dtTnADtl.Rows(intloop).Item("ActivityType") = 3 Then
                dblProdCapacity = Val(FrontObject.RetrieveInfo("Itemcostsheet", _
                    "ComponentType = 2 And ItemID = '" & Trim(dtContextInfo.Rows(0).Item("ItemID")) & "' " _
                        & " And ComponentID = '" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) & "'", _
                    "numVal1"))
            End If
            ' -------------------------------------------------------------------------------

            ' -- Get Sub-Activity, if Applicable --------------------------------------------
            strSubActFirstID = "" : strSubActEstimatedDt = ""
            If InStr("__5__6__7__8__", "_" & Format(dtTnADtl.Rows(intloop).Item("ActivityType"), "0") & "_") > 0 Then
                GetFirstSubActivity(dtTnADtl.Rows(intloop), dtSubActDtl, strSubActFirstID, strSubActEstimatedDt)
                If Trim(strSubActFirstID) <> "" AndAlso Trim(strSubActEstimatedDt) = "" Then
                    If Not IsDBNull(dtTnADtl.Rows(intloop).Item("StartEstimatedDt")) Then
                        strSubActEstimatedDt = CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("StartEstimatedDt"))
                    Else
                        strSubActEstimatedDt = CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("EstimatedDt"))
                    End If
                End If
            End If
            ' -------------------------------------------------------------------------------

            ' -- Identify Team / Responsibility ---------------------------------------------
            drPOTeam = dtPOTeam.Select("TeamTypeID = '" & Trim(dtTnADtl.Rows(intloop).Item("ResponsibilityID")) & "'")
            If drPOTeam.Length > 0 Then
                strSubTeamID = Trim(drPOTeam(0).Item("TeamID"))
            Else : strSubTeamID = Trim(dtContextInfo.Rows(0).Item("MRTeam"))
            End If
            ' -------------------------------------------------------------------------------

            ' -- Generate Secondary TnA, i.e., for BOM --------------------------------------
            If Trim(dtTnADtl.Rows(intloop).Item("ActivityID1")) <> "" Then
                IsSuccess = GenerateTnAForItemType(dtContextInfo.Rows(0), dtTnADtl.Rows(intloop), dtPOTeam)
                IsSuccess = False
            Else : IsSuccess = True
            End If
            ' -------------------------------------------------------------------------------

            ' -- Save TnA Details -----------------------------------------------------------
            If IsSuccess Then
                strNewRowID = CommonFxn.GenerateNewID("POTnA")
                strSql = " If Exists(Select * From POTNA Where POItemDtlRowID = '" & strPOItemDtlID & "' And ActivityID = '" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) & "')" & _
                    " Begin " & _
                    "   Update POTNA Set recEnable = 1, ActualDt = NULL, recDt = getDate() Where POItemDtlRowID = '" & strPOItemDtlID & "' And ActivityID = '" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) & "'" & _
                    " End" & _
                    " Else Begin" & _
                    " INSERT INTO POTNA (pRowID, LocID, POItemDtlRowID, NotRqd, ItemType, MaterialID, ActivityID, " & _
                    " StartsysEstimated, sysEstimated, StartEstimatedDt, EstimatedDt, StartActualDt, ActualDt, " & _
                    " SubTeamType, SubTeamID, JointResponsibilityID, SubActDueID, SubActEstimatedDt, ProdCapacity, " & _
                    " recEnable, recDirty, recUser) " & _
                    " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strPOItemDtlID & "', 0, " & _
                    " " & IIf(Trim(dtTnADtl.Rows(intloop).Item("ActivityID1")) = "", "null", "'" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID1")) & "'") & ", " & _
                    " null, " & _
                    " " & IIf(Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) = "", "null", "'" & Trim(dtTnADtl.Rows(intloop).Item("ActivityID")) & "'") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("StartEstimatedDt"), 1), 1) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("EstimatedDt"), 1), 1) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("StartEstimatedDt"), 1), 1) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("EstimatedDt"), 1), 1) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("StartActualDt"), 1), 1) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(intloop).Item("ActualDt"), 1), 1) & ", " & _
                    " '" & Trim(dtTnADtl.Rows(intloop).Item("ResponsibilityID")) & "', " & _
                    " " & IIf(Trim(strSubTeamID) = "", "null", "'" & Trim(strSubTeamID) & "'") & ", " & _
                    " '" & Format(dtTnADtl.Rows(intloop).Item("JointResponsibilityID"), "00") & "', " & _
                    " " & IIf(Trim(strSubActFirstID) = "", "NULL", "'" & Trim(strSubActFirstID) & "'") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(strSubActEstimatedDt, 1) & ", " & _
                    " " & dblProdCapacity & ", " & _
                    " 1, 1, '" & CommonFxn.User.ID & "') End"

                If CommonFxn.ExecuteQuery(strSql) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return False
                End If
            End If
            ' -------------------------------------------------------------------------------
        Next


        CommonFxn.ExecuteQuery("Commit Tran")
        ' ====================================================================================================
        Return True
    End Function

    Public Function RevisePOTnA(ByVal strPOItemDtlID As String, ByVal dtTnAEndDt As Object) As Boolean
        Dim intTnALoop, intShipDaysEarlier, intShipDaysNow, intActivityDaysEarlier, intActivityDaysNow As Integer
        Dim strQry As String
        Dim dtEstimatedDt, dtStartEstimatedDt As Date
        Dim blnCanPlanOnHoliday As Boolean

        blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0

        If IsDBNull(dtTnAEndDt) Then Return False

        ' -- Load Data ---------------------------------------------------------------
        ' Load PO Item Detail
        strQry = " Select StartDt, EndDt From POItemDtl  " & _
            " Where pRowID = '" & Trim(strPOItemDtlID) & "' "
        ' Load Activity List
        strQry &= "     " & Chr(253) & "        " & _
            " Select PoTnA.pRowID, gdActivity.numVal3 As ActivityType, " & _
            " PoTnA.EstimatedDt, PoTnA.StartEstimatedDt, PoTnA.StartActualDt " & _
            " From PoTnA " & _
            " Inner JOin GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = POTnA.ActivityID " & _
            " Where PoTnA.PoItemDtlRowID = '" & Trim(strPOItemDtlID) & "' And PoTnA.ActualDt is null " & _
            " Order by PoTnA.EstimatedDt, PoTnA.StartEstimatedDt, PoTnA.pRowID "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return False
        If ds.Tables(1).Rows.Count < 1 Then Return True
        ' ----------------------------------------------------------------------------

        intShipDaysEarlier = DateDiff(DateInterval.Day, ds.Tables(0).Rows(0).Item("StartDt"), ds.Tables(0).Rows(0).Item("EndDt"))
        intShipDaysNow = DateDiff(DateInterval.Day, ds.Tables(0).Rows(0).Item("StartDt"), dtTnAEndDt)

        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            Return False
        End If

        For intTnALoop = 0 To ds.Tables(1).Rows.Count - 1
            dtStartEstimatedDt = ds.Tables(1).Rows(intTnALoop).Item("StartEstimatedDt")
            dtEstimatedDt = ds.Tables(1).Rows(intTnALoop).Item("EstimatedDt")

            intActivityDaysEarlier = DateDiff(DateInterval.Day, ds.Tables(0).Rows(0).Item("StartDt"), dtEstimatedDt)
            intActivityDaysNow = intActivityDaysEarlier * intShipDaysNow / intShipDaysEarlier
            dtEstimatedDt = dtEstimatedDt.AddDays(intActivityDaysNow - intActivityDaysEarlier)
            If Not blnCanPlanOnHoliday Then dtEstimatedDt = FrontObject.GetWorkingDay(dtEstimatedDt, -1)

            ' Revise Estimated Start Date
            If IsDBNull(ds.Tables(1).Rows(intTnALoop).Item("StartActualDt")) Then
                If InStr("__2__3__", "_" & Format(ds.Tables(1).Rows(intTnALoop).Item("ActivityType"), "0") & "_") > 0 Then
                    intActivityDaysEarlier = DateDiff(DateInterval.Day, ds.Tables(0).Rows(0).Item("StartDt"), dtStartEstimatedDt)
                    intActivityDaysNow = intActivityDaysEarlier * intShipDaysNow / intShipDaysEarlier
                    dtStartEstimatedDt = dtStartEstimatedDt.AddDays(intActivityDaysNow - intActivityDaysEarlier)
                    If Not blnCanPlanOnHoliday Then dtStartEstimatedDt = FrontObject.GetWorkingDay(dtStartEstimatedDt, -1)
                Else
                    dtStartEstimatedDt = dtEstimatedDt
                End If
            End If

            strQry = " Update POTnA set " & _
                " StartEstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtStartEstimatedDt, intDtFormat), intDtFormat) & ", " & _
                " EstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEstimatedDt, intDtFormat), intDtFormat) & ", " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & ds.Tables(1).Rows(intTnALoop).Item("pRowID") & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
        Next

        ' -- Update POItemDtl --------------------------------------------------------
        If Not UpdatePOItemProductionQty(strPOItemDtlID) Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' ----------------------------------------------------------------------------

        CommonFxn.ExecuteQuery("Commit Tran")
        Return True
    End Function

    Public Function CopyPOTnA(ByVal strPOItemDtlID_CopyTo As String, ByVal strPOItemDtlID_CopyFrom As String) As Boolean
        If Trim(strPOItemDtlID_CopyTo) = "" Or Trim(strPOItemDtlID_CopyFrom) = "" Then Return True

        Dim intLoop As Integer
        Dim strQry, strNewTnARowID, strSubTeamID As String
        Dim blnActualSys As Boolean
        Dim DataSet As DataSet
        Dim dtPOItemTnA As DataTable

        blnActualSys = CommonFxn.GetOption("301016014")

        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            Return False
        End If
        ' -------- Load TnA ------------------------------------------------
        strQry = " Select pRowID, LocID, ActivityID, NotRqd, RqdForSalesOrder, RqdForPurchaseOrder, " & _
            " StartsysEstimated, sysEstimated, StartEstimatedDt, EstimatedDt, " & _
            " StartActualDt, ActualDt, SubTeamType, SubTeamID, " & _
            " ISNULL(SubActDueID,'') AS SubActDueID, SubActEstimatedDt, Remarks " & _
            " From POTnA " & _
            " Where POItemDtlRowID = '" & strPOItemDtlID_CopyFrom & "' "
        DataSet = CommonFxn.GetData(strQry)
        dtPOItemTnA = DataSet.Tables(0)
        If dtPOItemTnA.Rows.Count < 1 Then Return False
        '------------------------------------------------------------------

        ' -------- Insert TnA ---------------------------------------------
        For intLoop = 0 To dtPOItemTnA.Rows.Count - 1
            strSubTeamID = Trim(dtPOItemTnA.Rows(intLoop).Item("SubTeamID"))

            'If dtTgtPO.Rows.Count < 1 Then
            '    strSubTeamID = Trim(dtPOItemTnA.Rows(intLoop).Item("SubTeamID"))
            'Else
            '    If Trim(dtPOItemTnA.Rows(intLoop).Item("SubTeamType")) = "02" And Trim(dtTgtPO.Rows(0).Item("LRID")) <> "" Then
            '        strSubTeamID = Trim(dtTgtPO.Rows(0).Item("LRID"))
            '    ElseIf Trim(dtPOItemTnA.Rows(intLoop).Item("SubTeamType")) = "03" And Trim(dtTgtPO.Rows(0).Item("QRID")) <> "" Then
            '        strSubTeamID = Trim(dtTgtPO.Rows(0).Item("QRID"))
            '    ElseIf Trim(dtPOItemTnA.Rows(intLoop).Item("SubTeamType")) = "04" And Trim(dtTgtPO.Rows(0).Item("QPAID")) <> "" Then
            '        strSubTeamID = Trim(dtTgtPO.Rows(0).Item("QPAID"))
            '    Else
            '        strSubTeamID = Trim(dtTgtPO.Rows(0).Item("MRTeam"))
            '    End If
            'End If

            strNewTnARowID = CommonFxn.GenerateNewID("POTnA")
            strQry = "Insert into POTnA (pRowID, LocID, POItemDtlRowID, ActivityID, NotRqd, RqdForSalesOrder, RqdForPurchaseOrder, " & _
                " StartsysEstimated, sysEstimated, StartEstimatedDt, EstimatedDt, StartActualDt, ActualDt, " & _
                " SubTeamType, SubTeamID, SubActDueID, SubActEstimatedDt, Remarks, recDirty, recEnable, recUser) " & _
                " Values ( '" & strNewTnARowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strPOItemDtlID_CopyTo & "', " & _
                " '" & dtPOItemTnA.Rows(intLoop).Item("ActivityID") & "', " & _
                " " & dtPOItemTnA.Rows(intLoop).Item("NotRqd") & ", " & _
                " " & dtPOItemTnA.Rows(intLoop).Item("RqdForSalesOrder") & ", " & _
                " " & dtPOItemTnA.Rows(intLoop).Item("RqdForPurchaseOrder") & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("StartsysEstimated"), intDtFormat), intDtFormat) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("sysEstimated"), intDtFormat), intDtFormat) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("StartEstimatedDt"), intDtFormat), intDtFormat) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("EstimatedDt"), intDtFormat), intDtFormat) & ", "
            If Not blnActualSys And UCase(Mid(dtPOItemTnA.Rows(intLoop).Item("ActivityID"), 1, 3)) = "SYS" Then
                strQry &= " null, null, "
            Else
                strQry &= " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("StartActualDt"), intDtFormat), intDtFormat) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("ActualDt"), intDtFormat), intDtFormat) & ", "
            End If
            strQry &= " '" & dtPOItemTnA.Rows(intLoop).Item("SubTeamType") & "', " & _
                " " & IIf(Trim(strSubTeamID) = "", "null", "'" & Trim(strSubTeamID) & "'") & ", " & _
                " " & IIf(Trim(dtPOItemTnA.Rows(intLoop).Item("SubActDueID")) = "", "NULL", "'" & Trim(dtPOItemTnA.Rows(intLoop).Item("SubActDueID")) & "'") & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("SubActEstimatedDt"), intDtFormat), intDtFormat) & ", " & _
                " '" & Replace(dtPOItemTnA.Rows(intLoop).Item("Remarks"), "'", "''") & "', " & _
                " 1, 1, '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(strQry, strNewTnARowID, "Insertion", "POTnA") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If

            If Not CopyComments("41", dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If

            If Not CopyEnclosures("41", dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID, True) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If

            If Not CopyPOTnATargetRevision(dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If

            If Not CopyPOTnASubActDtl(dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If


            If Not CopyPOTnACheckList(dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If

            If Not CopyProductionFeedback(dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
        Next

        ' --- Update Start & End Dates to PO Item Detail --------------------------------
        strQry = " SELECT StartDt, EndDt, TnAAddDt FROM POItemDtl Where pRowID = '" & Trim(strPOItemDtlID_CopyFrom) & "' "
        ds = CommonFxn.GetData(strQry)
        If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
            strQry = " Update POItemDtl set " & _
                " StartDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("StartDt"))) & ", " & _
                " EndDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("EndDt"))) & ", " & _
                " TnAAddDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("TnAAddDt"))) & ", " & _
                " recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
                " Where pRowID = '" & Trim(strPOItemDtlID_CopyTo) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
        End If
        ' -------------------------------------------------------------------------------

        CommonFxn.ExecuteQuery("Commit Tran")
        '------------------------------------------------------------------
        Return True
    End Function

    Public Function MovePOTnA(ByVal strPOItemDtlID_MoveTo As String, ByVal strPOItemDtlID_MoveFrom As String) As Boolean
        If Trim(strPOItemDtlID_MoveTo) = "" Or Trim(strPOItemDtlID_MoveFrom) = "" Then Return True

        Dim strSql As String

        ' ======== Clear Old TnA, if any =====================================================================
        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            Return False
        End If

        ' -- Delete T n A ---------------------------------------------------------------
        If Not DeletePOTnA(strPOItemDtlID_MoveTo) Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------------
        ' ====================================================================================================

        ' ======== Move TnA ==================================================================================
        ' -- Move T n A -----------------------------------------------------------------
        strSql = " Update POTnA SET POItemDtlRowID = '" & Trim(strPOItemDtlID_MoveTo) & "', " & _
            " recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
            " Where POItemDtlRowID = '" & Trim(strPOItemDtlID_MoveFrom) & "' "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------------

        ' -- Move Inspections -----------------------------------------------------------
        strSql = " Update QRPOItemdtl SET POItemDtlRowID = '" & Trim(strPOItemDtlID_MoveTo) & "', " & _
            " recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
            " Where POItemDtlRowID = '" & Trim(strPOItemDtlID_MoveFrom) & "' "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------------

        ' --- Update Start & End Dates to PO Item Detail --------------------------------
        strSql = " SELECT StartDt, EndDt, TnAAddDt FROM POItemDtl Where pRowID = '" & Trim(strPOItemDtlID_MoveFrom) & "' "
        ds = CommonFxn.GetData(strSql)
        If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
            strSql = " Update POItemDtl set " & _
                " StartDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("StartDt"))) & ", " & _
                " EndDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("EndDt"))) & ", " & _
                " TnAAddDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("TnAAddDt"))) & ", " & _
                " recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
                " Where pRowID = '" & Trim(strPOItemDtlID_MoveTo) & "' "
            If CommonFxn.ExecuteQuery(strSql) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
        End If
        ' -------------------------------------------------------------------------------
        ' ====================================================================================================

        ' ======== Reset Old PO Data =========================================================================
        ' --- Reset TnA Details ---------------------------------------------------------
        strSql = " Update POItemDtl SET StartDt = null, EndDt = null, TnAAddDt = null " & _
            " Where pRowID = '" & Trim(strPOItemDtlID_MoveFrom) & "' "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------------

        ' --- Cancel Old PO Item Hdr ----------------------------------------------------
        strSql = " Update POItemHdr SET Status = 50, recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
            " Where pRowID IN (Select POItemDtl.POItemHdrID FROM POItemDtl " & _
            "                       WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID AND POItemDtl.pRowID = '" & Trim(strPOItemDtlID_MoveFrom) & "' " & _
            "               ) "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------------

        ' --- Cancel Old PO -------------------------------------------------------------
        strSql = " Update POHdr SET Status = 50, recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
            " Where pRowID NOT IN (Select POItemHdr.POID FROM POItemHdr " & _
            "                       WHERE POItemHdr.POID = POHdr.pRowID AND POItemHdr.Status <> 50" & _
            "                     )  " & _
            "   AND pRowID IN (Select POItemHdr.POID FROM POItemDtl " & _
            "                       INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID" & _
            "                       WHERE POItemHdr.POID = POHdr.pRowID AND POItemDtl.pRowID = '" & Trim(strPOItemDtlID_MoveFrom) & "' " & _
            "                     ) "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------------
        CommonFxn.ExecuteQuery("Commit Tran")
        ' ====================================================================================================

        Return True
    End Function

    Public Function UpdateCommonActivityDates(ByVal drPO As DataRow, ByVal drTnA As DataRow, Optional ByVal IsUpdateRemark As Boolean = True) As Boolean
        If Val(drTnA.Item("IsCommonActivity")) < 1 Then Return True
        Dim sSQL, sDate As String
        Dim dsTemp As DataSet

        ' -- Identify Fields to Update ---------------------------
        sSQL = ""
        If Val(drTnA.Item("IsEstimatedDtDirty")) > 0 Then
            sSQL &= " StartEstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("StartEstimatedDt"))) & ", " & _
                " PlanDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("PlanDt"))) & ", " & _
                " EstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("EstimatedDt"))) & ", "
        End If
        If Val(drTnA.Item("IsActualDtDirty")) > 0 Then
            sSQL &= " StartActualDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("StartActualDt"))) & ", " & _
                " ActualDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("ActualDt"))) & ", "
        End If

        If Val(drTnA.Item("IsSubTeamMemberDirty")) > 0 Then
            sSQL &= " SubTeamMemberID = " & IIf(Trim(drTnA.Item("SubTeamMemberID")) <> "", "'" & Trim(drTnA.Item("SubTeamMemberID")) & "'", "NULL") & ", "
        End If
        If Trim(sSQL) = "" Then Return True

        If IsUpdateRemark Then sSQL &= " Remarks = '" & Replace(drTnA.Item("Remarks"), "'", "''") & "', "
        ' --------------------------------------------------------

        ' -- Build Query -----------------------------------------
        sSQL = " Update POTnA set " & sSQL & " " & _
            " recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
            " From POTnA pTnA " & _
            " Inner Join POItemDtl on POItemDtl.pRowID = pTnA.POItemDtlRowID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " Where CONVERT(int,POHdr.Status) in (0,20,70) And POItemHdr.Status in (0,20) " & _
            "   AND POHdr.CustomerID = '" & Trim(drPO.Item("CustomerID")) & "' " & _
            "   AND POHdr.VendorID = '" & Trim(drPO.Item("VendorID")) & "' " & _
            "   AND POItemDtl.ItemID = '" & Trim(drPO.Item("ItemID")) & "' " & _
            "   AND ISNULL(POItemDtl.ColorID,'') = '" & Trim(drPO.Item("ItemColorID")) & "' " & _
            "   AND pTnA.ActivityID = '" & Trim(drTnA.Item("ActivityID")) & "' "
        If Trim(drPO.Item("SeasonID")) <> "" Then
            sSQL &= "   AND ISNULL(POHdr.SeasonID,'') = '" & Trim(drPO.Item("SeasonID")) & "' "
        ElseIf Not IsDBNull(drPO.Item("ConfirmDelDt")) Then
            sSQL &= "   AND ABS(DATEDIFF(dd,POItemHdr.ConfirmDelDt,'" & CommonFxn.DateCheck.DateToString(drPO.Item("ConfirmDelDt"), 0) & "')) <= 30 "
        End If
        ' --------------------------------------------------------

        ' -- Save TnA Details ------------------------------------
        If CommonFxn.ExecuteQuery(sSQL) < 0 Then Return False
        ' --------------------------------------------------------

        ' -- Save TnA Details ------------------------------------
        If Val(drTnA.Item("IsEstimatedDtDirty")) > 0 Then
            sSQL = " SELECT Max(pTnA.EstimatedDt) As EstimatedDt " & _
                " FROM POTnA pTnA " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = pTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Where CONVERT(int,POHdr.Status) in (0,20,70) And POItemHdr.Status in (0,20) " & _
                "   AND POHdr.CustomerID = '" & Trim(drPO.Item("CustomerID")) & "' " & _
                "   AND POHdr.VendorID = '" & Trim(drPO.Item("VendorID")) & "' " & _
                "   AND POItemDtl.ItemID = '" & Trim(drPO.Item("ItemID")) & "' " & _
                "   AND ISNULL(POItemDtl.ColorID,'') = '" & Trim(drPO.Item("ItemColorID")) & "' " & _
                "   AND pTnA.ActivityID = '" & Trim(drTnA.Item("ActivityID")) & "' "
            If Not IsDBNull(drPO.Item("ConfirmDelDt")) Then
                sSQL &= "   AND ABS(DATEDIFF(dd,POItemHdr.ConfirmDelDt,'" & CommonFxn.DateCheck.DateToString(drPO.Item("ConfirmDelDt"), 0) & "')) <= 30 "
            End If
            dsTemp = CommonFxn.GetData(sSQL)
            If dsTemp.Tables(0).Rows.Count < 1 OrElse IsDBNull(dsTemp.Tables(0).Rows(0)("EstimatedDt")) Then Return False

            sDate = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dsTemp.Tables(0).Rows(0)("EstimatedDt")))
            sSQL = " Update POItemDtl SET EndDt = (CASE WHEN EndDt > " & sDate & " THEN EndDt ELSE " & sDate & " END) " & _
                " FROM POItemDtl" & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join POTnA pTnA on pTnA.POItemDtlRowID = POItemDtl.pRowID  " & _
                " Where CONVERT(int,POHdr.Status) in (0,20,70) And POItemHdr.Status in (0,20) " & _
                "   AND POHdr.CustomerID = '" & Trim(drPO.Item("CustomerID")) & "' " & _
                "   AND POHdr.VendorID = '" & Trim(drPO.Item("VendorID")) & "' " & _
                "   AND POItemDtl.ItemID = '" & Trim(drPO.Item("ItemID")) & "' " & _
                "   AND ISNULL(POItemDtl.ColorID,'') = '" & Trim(drPO.Item("ItemColorID")) & "' " & _
                "   AND pTnA.ActivityID = '" & Trim(drTnA.Item("ActivityID")) & "' "
            If Not IsDBNull(drPO.Item("ConfirmDelDt")) Then
                sSQL &= "   AND ABS(DATEDIFF(dd,POItemHdr.ConfirmDelDt,'" & CommonFxn.DateCheck.DateToString(drPO.Item("ConfirmDelDt"), 0) & "')) <= 30 "
            End If
            If CommonFxn.ExecuteQuery(sSQL) < 0 Then Return False
        End If
        ' --------------------------------------------------------
        Return True
    End Function

    Public Function UpdateCommonCheckList(ByVal drPO As DataRow, ByVal sPOTnARowID As String, ByVal sActivityID As String) As Boolean
        Dim sSQL, sQry1, strNewDtlID As String
        Dim dsTemp As DataSet
        Dim iLoop, jLoop As Integer

        If Trim(sPOTnARowID) = "" OrElse Trim(sActivityID) = "" Then Return True

        ' -- Build Query  ----------------------------------------
        sSQL = " SELECT pTnA.pRowID " & _
            " FROM POTnA pTnA " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = pTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " WHERE pTnA.pRowID <> '" & Trim(sPOTnARowID) & "' " & _
            "   AND CONVERT(int,POHdr.Status) in (0,20,70) And POItemHdr.Status in (0,20) " & _
            "   AND POHdr.CustomerID = '" & Trim(drPO.Item("CustomerID")) & "' " & _
            "   AND POHdr.VendorID = '" & Trim(drPO.Item("VendorID")) & "' " & _
            "   AND POItemDtl.ItemID = '" & Trim(drPO.Item("ItemID")) & "' " & _
            "   AND ISNULL(POItemDtl.ColorID,'') = '" & Trim(drPO.Item("ItemColorID")) & "' " & _
            "   AND pTnA.ActivityID = '" & Trim(sActivityID) & "' "
        If Not IsDBNull(drPO.Item("ConfirmDelDt")) Then
            sSQL &= "   AND ABS(DATEDIFF(dd,POItemHdr.ConfirmDelDt,'" & CommonFxn.DateCheck.DateToString(drPO.Item("ConfirmDelDt"), 0) & "')) <= 30 "
        End If

        sSQL &= "             " & Chr(253) & "                " & _
            " SELECT gdChk.pRowID As CheckListID, ISNULL(poChk.CheckListDs, gdChk.SizeGroupDescr) As CheckListDs, " & _
            "       pochk.DiscussDt, pochk.DoneDt, ISNULL(poChk.Remarks,'') As Remarks, ISNULL(poChk.recEnable,1) As recEnable " & _
            " FROM POTnACheckList poChk " & _
            " INNER Join GenSizeGroupMst gdChk on gdChk.pRowID = poChk.CheckListID AND poChk.POTnAID = '" & Trim(sPOTnARowID) & "' " & _
            " WHERE gdChk.GenRowID = '" & Trim(sActivityID) & "' "

        dsTemp = CommonFxn.GetData(sSQL)
        If IsNothing(dsTemp) OrElse dsTemp.Tables.Count < 2 OrElse dsTemp.Tables(0).Rows.Count < 1 OrElse dsTemp.Tables(1).Rows.Count < 1 Then Return True
        ' --------------------------------------------------------

        For iLoop = 0 To dsTemp.Tables(0).Rows.Count - 1
            If Trim(dsTemp.Tables(0).Rows(iLoop).Item("pRowID")) = "" Then Continue For
            sSQL = " DELETE FROM POTnACheckList WHERE POTnAID = '" & Trim(dsTemp.Tables(0).Rows(iLoop).Item("pRowID")) & "' "
            If CommonFxn.ExecuteQuery(sSQL) < 0 Then Return False

            For jLoop = 0 To dsTemp.Tables(1).Rows.Count - 1
                If IsDBNull(dsTemp.Tables(1).Rows(jLoop).Item("DiscussDt")) AndAlso IsDBNull(dsTemp.Tables(1).Rows(jLoop).Item("DoneDt")) Then Continue For
                strNewDtlID = CommonFxn.GenerateNewID("POTnACheckList")
                sQry1 = " INSERT INTO POTnACheckList (pRowID, LocID, POTnAID, " & _
                    " CheckListID, CheckListDs, DiscussDt, DoneDt, Remarks, recEnable, recUser ) " & _
                    " VALUES( '" & strNewDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(dsTemp.Tables(0).Rows(iLoop).Item("pRowID")) & "', " & _
                    " '" & Replace(Trim(dsTemp.Tables(1).Rows(jLoop).Item("CheckListID")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dsTemp.Tables(1).Rows(jLoop).Item("CheckListDs")), "'", "''") & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dsTemp.Tables(1).Rows(jLoop).Item("DiscussDt"))) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dsTemp.Tables(1).Rows(jLoop).Item("DoneDt"))) & ", " & _
                    " '" & Replace(Trim(dsTemp.Tables(1).Rows(jLoop).Item("Remarks")), "'", "''") & "', " & _
                    " " & Val(dsTemp.Tables(1).Rows(jLoop).Item("recEnable")) & ", " & _
                    " '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(sQry1) < 0 Then Return False
            Next
        Next

        Return True
    End Function

    Public Sub ValidateTestReport(ByVal POItemHdrID As String)
        Dim sSQL As String
        Dim dsTemp As DataSet

        ' Check if Validity Date of Test Report is less then POItem's Delivery Date, in case of Delivery Extension
        sSQL = " Select tbl.* From " & _
            "       (Select TestValidUpto = (Case When ISNULL(gd.numVal3,0) in (1,7) " & _
            "                       Then (Select Max(ValidUpto) From POTnATesting TR1 " & _
            "                                       Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
            "                                       Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
            "                                       Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
            "                                       Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
            "                                       Where PO1.CustomerID = POHdr.CustomerID " & _
            "                           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'')", "") & _
            "                                           And TR1.TestStatus <> 1 " & _
            "                                           And Dtl1.ItemID = POItemDtl.ItemID " & _
            "                                           And PoTnA1.ActivityID = PoTnA.ActivityID) " & _
            "                       Else Convert(datetime,null) End), " & _
            "       POItemHdr.DeliveryDt, ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.DeliveryDt,ISNULL(POItemHdr.ConfirmDelDt,POItemDtl.EndDt))) As LetestDelDt, POTnA.pRowID As POTnAID, " & _
            "       POItemDtl.StartDt, POItemDtl.EndDt, POItemDtl.pRowID As POItemDtlRowID " & _
            "       From POTnA" & _
            "       Inner Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = POTnA.ActivityID " & _
            "       Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            "       Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
            "       Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
            "       Where POItemHdr.pRowID = '" & Trim(POItemHdrID) & "'" & _
            " ) tbl " & _
            " Where tbl.TestValidUpto is not null And DateDiff(dd,tbl.TestValidUpto,tbl.LetestDelDt) > 0 "
        dsTemp = CommonFxn.GetData(sSQL)
        If dsTemp Is Nothing OrElse dsTemp.Tables.Count < 1 OrElse dsTemp.Tables(0).Rows.Count < 1 Then Exit Sub


        ' ----- Update ActualDt to Null of Test Report Activity in TnA ---------

        For i = 0 To dsTemp.Tables(0).Rows.Count - 1
            sSQL = " Update POTnA Set " & _
                " ActualDt = NULL, " & _
                " recDt = getDate(), recUser = '" & CommonFxn.User.ID & "'" & _
                " Where pRowID = '" & dsTemp.Tables(0).Rows(i).Item("POTnAID") & "'"

            CommonFxn.ExecuteQuery(sSQL)
        Next

        GenerateTestReportRelatedActivity(dsTemp.Tables(0).Rows(0).Item("POItemDtlRowID"), dsTemp.Tables(0).Rows(0).Item("StartDt"), dsTemp.Tables(0).Rows(0).Item("EndDt"))

    End Sub

    Public Function DeletePOTnA(ByVal strPOItemDtlID As String) As Boolean
        Dim strSql As String
        ' -- Revision Log ------------------------------------------------------------
        strSql = " Delete POTnATargetRevision " & _
            " Where POTnAID in (Select POTnA.pRowID From POTnA " & _
            "                       Where POTnA.pRowID = POTnATargetRevision.POTnAID AND POTnA.POItemDtlRowID = '" & Trim(strPOItemDtlID) & "'" & _
            "                   ) "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False
        ' ----------------------------------------------------------------------------

        ' -- Comment Log ------------------------------------------------------------
        strSql = " Delete CommentLog " & _
            " FROM CommentLog cl " & _
            " INNER JOIN Comment cm ON cm.pRowID = cl.CommentHdrID " & _
            " WHERE cm.ContextType='41' And cm.ContextID in (Select POTnA.pRowID From POTnA " & _
            "                       Where POTnA.pRowID = cm.ContextID AND POTnA.POItemDtlRowID = '" & Trim(strPOItemDtlID) & "'" & _
            "                   ) "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False

        strSql = " Delete Comment " & _
            " Where ContextType='41' And ContextID in (Select POTnA.pRowID From POTnA " & _
            "                       Where POTnA.pRowID = Comment.ContextID AND POTnA.POItemDtlRowID = '" & Trim(strPOItemDtlID) & "'" & _
            "                   ) "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False
        ' ----------------------------------------------------------------------------

        ' -- Enclosures --------------------------------------------------------------
        strSql = " Delete Enclosures " & _
            " Where ContextType='41' And ContextID in (Select POTnA.pRowID From POTnA " & _
            "                       Where POTnA.pRowID = Enclosures.ContextID AND POTnA.POItemDtlRowID = '" & Trim(strPOItemDtlID) & "'" & _
            "                   ) "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False
        ' ----------------------------------------------------------------------------

        ' -- PO TnA Testing ----------------------------------------------------------
        strSql = " Delete POTnATesting " & _
            " Where POTnARowID in (Select POTnA.pRowID From POTnA " & _
            "                       Where POTnA.pRowID = POTnATesting.POTnARowID AND POTnA.POItemDtlRowID = '" & Trim(strPOItemDtlID) & "'" & _
            "                   ) "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False
        ' ----------------------------------------------------------------------------

        ' -- Sub TnA -----------------------------------------------------------------
        strSql = " Delete POTnASubActDtl " & _
            " Where POTnAID in (Select POTnA.pRowID From POTnA " & _
            "                       Where POTnA.pRowID = POTnASubActDtl.POTnAID AND POTnA.POItemDtlRowID = '" & Trim(strPOItemDtlID) & "'" & _
            "                   ) "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False
        ' ----------------------------------------------------------------------------

        ' -- Check-List --------------------------------------------------------------
        strSql = " Delete POTnACheckList " & _
            " Where POTnAID in (Select POTnA.pRowID From POTnA " & _
            "                       Where POTnA.pRowID = POTnACheckList.POTnAID AND POTnA.POItemDtlRowID = '" & Trim(strPOItemDtlID) & "'" & _
            "                   ) "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False
        ' ----------------------------------------------------------------------------

        ' -- Production Log ----------------------------------------------------------
        strSql = " Delete ProductionFeedback " & _
            " Where POTnAID in (Select POTnA.pRowID From POTnA " & _
            "                       Where POTnA.pRowID = ProductionFeedback.POTnAID AND POTnA.POItemDtlRowID = '" & Trim(strPOItemDtlID) & "'" & _
            "                   ) "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False
        ' ----------------------------------------------------------------------------

        ' ----- Added by Mohit on 28 Aug 2015 ----------------------------------
        strSql = "Delete TnAPendingTempRemarks Where TnAPendingTempID in (Select pRowID from TnAAlertTempDtl where TnAID " & _
            " in (Select pRowID From POTnA Where POTnA.POItemDtlRowID  = '" & Trim(strPOItemDtlID) & "'))"
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False

        strSql = "Delete TnAAlertTempDtl Where TnaID in ( Select pRowID From POTnA Where POTnA.POItemDtlRowID = '" & Trim(strPOItemDtlID) & "')"
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False
        ' ----------------------------------------------------------------------

        ' -- Delete T n A ------------------------------------------------------------
        strSql = " Delete POTnA Where POItemDtlRowID = '" & Trim(strPOItemDtlID) & "' "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False
        ' ----------------------------------------------------------------------------

        ' -- Reset PO Item Detail ----------------------------------------------------
        strSql = " Update POItemDtl set StartDt=null, EndDt=null where pRowID = '" & Trim(strPOItemDtlID) & "' "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return False
        ' ----------------------------------------------------------------------------    
        Return True
    End Function
    Public Function GetPOTeamMissing(ByVal strPOID As String) As String
        Dim intLoop As Integer
        Dim strQry, strTeamString As String

        ' -- Check if PO has TnA generated -------------------------------------------
        strQry = " Select Count(*) From POHdr " & _
            " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
            " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            " Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            " Where POHdr.pRowID = '" & Trim(strPOID) & "' "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows(0).Item(0) > 0 Then Return ""
        ' ----------------------------------------------------------------------------

        ' -- Load Team List missing in PO --------------------------------------------
        strQry = " Select sys.SubID As MainID, ISNULL(ur.SubDescr,sys.SubDescr) As MainDescr " & _
            " From SysData22 sys " & _
            " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
            " Where sys.GenID='35' And sys.MainID='00' And sys.Priviledge = 1 " & _
            "       And ISNULL(ur.numVal1,sys.numVal1)=1 And ISNULL(ur.numVal2,sys.numVal2)=1 " & _
            "       And sys.SubID not in (Select POTeam.TeamType From POTeam " & _
            "                               Where POTeam.POID = '" & Trim(strPOID) & "' And POTeam.TeamType = sys.SubID) " & _
            " Order by sys.AddOnInfo, sys.SubID "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return ""
        ' ----------------------------------------------------------------------------

        ' -- Build Team String -------------------------------------------------------
        strTeamString = ""
        For intLoop = 0 To ds.Tables(0).Rows.Count - 1
            strTeamString &= IIf(Trim(strTeamString) = "", "", ", ") & Trim(ds.Tables(0).Rows(intLoop).Item("MainDescr"))
        Next
        ' ----------------------------------------------------------------------------
        Return strTeamString
    End Function

    Public Function GetPOTeamList(ByVal strPOID As String) As DataTable
        Dim strQry As String

        ' -- Load Data ---------------------------------------------------------------
        strQry = " Select sys.SubID As TeamTypeID, ISNULL(ur.SubDescr,sys.SubDescr) As TeamTypeDs, " & _
            " POTeam.TeamID, TeamName = st.UserName + ' (' + ISNULL(ur.SubDescr, (CASE WHEN ISNULL(sys.Form,'') <> '' THEN ISNULL(sys.Form,'') ELSE sys.SubDescr END)) + ')' " & _
            " From SysData22 sys " & _
            " Inner Join POTeam on POTeam.POID = '" & Trim(strPOID) & "' And POTeam.TeamType = sys.SubID " & _
            " Inner Join SubTeamHeader st on st.UserType = POTeam.TeamType And st.pRowID = POTeam.TeamID " & _
            " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
            " Where sys.GenID='35' And sys.MainID='00' And sys.Priviledge = 1 " & _
            "       And ISNULL(ur.numVal1,sys.numVal1)=1 And ISNULL(ur.numVal2,sys.numVal2)=1 " & _
            " Order by TeamTypeID, TeamName "
        ds = CommonFxn.GetData(strQry)
        ' ----------------------------------------------------------------------------

        Return ds.Tables(0)
    End Function

    Private Function GenerateTnAForItemType(ByVal drContext As DataRow, ByVal drPOTnA As DataRow, ByVal dtPOTeam As DataTable) As Boolean
        Dim intMatLoop, intGenerated, IsBOMColorSizeApplicability As Integer
        Dim dtMat As DataTable

        IsBOMColorSizeApplicability = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~43"))

        ' == Load Bill of Material ==========================================================================
        ' --- Build View ----------------------------------------------------------------
        strQry = " Select cs.pRowID As ItemCSRowID, ISNULL(cs.MaterialID,'') As MaterialID, ISNULL(cs.Consumption,0) As Consumption, " & _
            "   ISNULL(cs.AddOnInfo,'') As AddOnInfo, " & _
            "   ISNULL(cs.CalFormulaL,0) As CalFormulaL, ISNULL(cs.CalFormulaW,0) As CalFormulaW, " & _
            "   ISNULL(cs.CalFormulaH,0) As CalFormulaH, ISNULL(cs.CalFormulaNo,0) As CalFormulaNo, "
        If IsBOMColorSizeApplicability > 0 And Val(drContext.Item("IsColor")) > 0 And Trim(drContext.Item("ColorID")) <> "" Then
            strQry &= " IsColorApplicable = (CASE WHEN ISNULL(cs.numVal3,0) in (1,3,5,7) THEN [dbo].[GetItemBOMColorApplicability]( cs.pRowID, '" & Trim(drContext.Item("ColorID")) & "') ELSE 1 END), "
        Else : strQry &= " 1 As IsColorApplicable, "
        End If
        If IsBOMColorSizeApplicability > 0 And Val(drContext.Item("IsSize")) > 0 Then
            strQry &= " SizeWise = (CASE WHEN ISNULL(cs.numVal3,0) in (2,3,6,7) THEN ISNULL((SELECT COUNT(*) FROM ItemCostsheetColorSizeDetails csd WHERE ISNULL(csd.StyleSizeID,'') <> '' AND csd.ItemCSRowID = cs.pRowID),0) ELSE 0 END), "
        Else : strQry &= " 0 As SizeWise, "
        End If
        If IsBOMColorSizeApplicability > 0 Then
            strQry &= " ISNULL(cs.numVal3,0) As MaterialApplicability, "
        Else : strQry &= " 0 As MaterialApplicability, "
        End If

        strQry &= "   ISNULL(gdCatg.numVal1,0) As MaterialHasColor, " & _
            "   ISNULL(mm.WorkFlowID,gdCatg.chrVal1) As WorkFlowID, ISNULL(TnAMst.CalenderDays,0) As TnADays, cs.SeqNo " & _
            " From ItemCostsheet cs " & _
            " Inner Join MaterialMst mm On mm.pRowID = cs.MaterialID " & _
            " Inner join GenMst gdCatg on gdCatg.GenID='140' AND gdCatg.pGenRowID = mm.CategoryID " & _
            " Inner Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(mm.WorkFlowID,gdCatg.chrVal1) " & _
            " Where cs.ComponentType = 1 And cs.ItemID = '" & Trim(drContext.Item("ItemID")) & "' " & _
            "           And ISNULL(Convert(int,mm.ItemTypeID),0) = " & Val(drPOTnA.Item("ActivityID1")) & " "
        ' -------------------------------------------------------------------------------

        ' --- Build View ----------------------------------------------------------------
        strQry = " Select v.ItemCSRowID, v.MaterialID, v.Consumption, v.AddOnInfo, v.MaterialApplicability, v.SizeWise, " & _
            "   v.CalFormulaL, v.CalFormulaW, v.CalFormulaH, v.CalFormulaNo, " & _
            "   OrderQty = (CASE WHEN v.SizeWise < 1 Then " & Val(drContext.Item("OrderQty")) & " " & _
            "                   ELSE [dbo].[GetItemBOM_SizeWiseOrderQty]( v.ItemCSRowID, '" & Trim(drContext.Item("POItemDtlRowID")) & "', " & _
            "                                                           (CASE WHEN ISNULL(v.MaterialApplicability,0) in (1,3,5,7) THEN '" & Trim(drContext.Item("ColorID")) & "' ELSE '' END)) " & _
            "               END), " & _
            "   v.MaterialHasColor, v.WorkFlowID, v.TnADays, v.SeqNo " & _
            " From (" & strQry & ") v " & _
            " Where v.IsColorApplicable > 0 " & _
            " Order by v.SeqNo, v.ItemCSRowID "
        ' -------------------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        dtMat = ds.Tables(0)
        If dtMat.Rows.Count < 1 Then Return False
        ' ====================================================================================================

        intGenerated = 0
        For intMatLoop = 0 To dtMat.Rows.Count - 1
            If GenerateMaterialTnA(drContext, drPOTnA, dtMat.Rows(intMatLoop), dtPOTeam) Then intGenerated += 1
        Next

        Return intGenerated > 0
    End Function
    Private Function GenerateMaterialTnA(ByVal drContext As DataRow, ByVal drPOTnA As DataRow, ByVal drMat As DataRow, ByVal dtPOTeam As DataTable) As Boolean
        If Val(drMat.Item("OrderQty")) <= 0 Then Return True

        Dim intMatTnALoop, intDaysDifference, intDaysReqd, intAddDays, intExtraDays As Integer
        Dim strSQL, strView, strDaysReqd, strNewRowID, strSubTeamID, strMatSubActFirstID, strMatSubActEstimatedDt As String
        Dim dtEstimatedDt, dtStartEstimatedDt As Date
        Dim dtMatTnADtl, dtMatSubActDtl As DataTable
        Dim drPOTeam() As DataRow
        Dim dblReqdQty As Double
        Dim blnCanPlanOnHoliday As Boolean

        blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0
        intDaysDifference = CommonFxn.DateCheck.GetDatesDifference(drPOTnA.Item("StartEstimatedDt"), drPOTnA.Item("EstimatedDt"))
        strDaysReqd = IIf(intDaysDifference < drMat.Item("TnADays"), "StartsAfter", "DaysReqd")

        ' ======== Load Template =============================================================================
        strView = " Select tm.ActivityID, tm.ActivityID1, tm." & strDaysReqd & " As DaysReqd, " & _
            " tm.StartsAfter As StartDays, tm.DaysReqd As EndDays, " & _
            " tm.NotRqdForRepeat, tm.ResponsibilityID, Convert(int, tm.JointResponsibilityID) As JointResponsibilityID " & _
            " From TnAInspecRoute tm " & _
            " Where tm.TnAHdrID = '" & Trim(drMat.Item("WorkFlowID")) & "' " & _
            "   " & IIf(drContext.Item("OrderType") = 1, "And tm.NotRqdForRepeat = 0", "") & " "
        ' ---------------------------------------------------
        '' -- Load TnA Template ------------------------------
        strSQL = " Select ISNULL(tbl.ActivityID,'') As ActivityID, ISNULL(tbl.ActivityID1,'') As ActivityID1, " & _
            " ISNULL(gdActivity.numVal3,0) As ActivityType,  " & _
            " Max(tbl.DaysReqd) As DaysReqd, Min(tbl.StartDays) As StartDays, Max(tbl.EndDays) As EndDays, " & _
            " Min(tbl.NotRqdForRepeat) As NotRqdForRepeat, Min(tbl.ResponsibilityID) As ResponsibilityID, " & _
            " Min(tbl.JointResponsibilityID) As JointResponsibilityID, " & _
            " Convert(datetime,null) As StartEstimatedDt, Convert(datetime,null) As EstimatedDt, " & _
            " Convert(datetime,null) As StartActualDt, Convert(datetime,null) As ActualDt " & _
            " From (" & strView & " ) tbl " & _
            " Inner Join GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = tbl.ActivityID " & _
            " Where 1=1 " & _
            " Group by tbl.ActivityID, tbl.ActivityID1, gdActivity.numVal3 " & _
            " Order by EndDays, StartDays, ActivityID, ActivityID1 "
        ' ---------------------------------------------------
        ' -- Get Calendar Days ------------------------------
        strSQL &= "          " & Chr(253) & "            " & _
            " Select ISNULL(Max(DaysReqd),0) As DaysReqd From (" & strView & " ) tbl "
        ' ---------------------------------------------------
        ' -- Get Sub Activity Template ----------------------
        strSQL &= "          " & Chr(253) & "            " & _
            " Select TnI.ActivityID, TnI.ActivityID1, TnI.ActivityDescr, gdAct.numVal3 AS ActivityTypeID, TnD.pRowID As TnAInspecRouteDtlRowID, " & _
            " sAct.SubID As SubActivityID, ISNULL(TnD.SubActivityDescr,ISNULL(uAct.SubDescr,sAct.SubDescr)) As SubActivityDescr, " & _
            " ISNULL(TnD.DaysReqd,ISNULL(uAct.NumVal2,sAct.NumVal2)) As DaysReqd, " & _
            " ISNULL(Convert(int,TnD.AssoTypeID),ISNULL(uAct.Priviledge,sAct.Priviledge)) As AssoTypeID, sAct.AddOnInfo " & _
            " From TnAInspecRoute TnI " & _
            " Inner Join GenMst gdAct on gdAct.GenID='045' And gdAct.pGenRowID = TnI.ActivityID " & _
            " Inner Join sysData22 sAct On sAct.GenID='46' And Convert(int, sAct.MainID) = gdAct.numVal3 " & _
            " Left Join userData22 uAct On uAct.GenID=sAct.GenID And uAct.MainID = sAct.MainID And uAct.SubID = sAct.SubID " & _
            " Left Join TnAInspecRouteDtl TnD on TnD.TnAActRowID = tnI.pRowID And TnD.SubActivityID = sAct.SubID " & _
            " Where TnI.TnAHdrID = '" & Trim(drMat.Item("WorkFlowID")) & "' " & _
            "       And Substring(sAct.SubID,1,1) = '" & IIf(drContext.Item("POTypeID") > 50, "P", IIf(drContext.Item("POTypeID") > 20, "S", "C")) & "' " & _
            " Order by TnI.ActivityID, sAct.SubID "
        ' ---------------------------------------------------
        ds = CommonFxn.GetData(strSQL)
        dtMatTnADtl = ds.Tables(0)
        intDaysReqd = ds.Tables(1).Rows(0).Item(0)
        dtMatSubActDtl = ds.Tables(2)
        ' ====================================================================================================

        ' ======== Generate TnA ==============================================================================
        For intMatTnALoop = 0 To dtMatTnADtl.Rows.Count - 1
            dtEstimatedDt = drPOTnA.Item("StartEstimatedDt")
            dtStartEstimatedDt = drPOTnA.Item("StartEstimatedDt")

            dblReqdQty = drMat.Item("Consumption") * Val(drMat.Item("OrderQty"))

            ' -- Calculate Target Date(s) ---------------------------------------------------
            intAddDays = dtMatTnADtl.Rows(intMatTnALoop).Item("DaysReqd")
            intExtraDays = (intDaysDifference - intDaysReqd)
            intExtraDays = (intExtraDays * intAddDays) / IIf(intDaysReqd <= 0, 1, intDaysReqd)
            intAddDays += intExtraDays

            dtMatTnADtl.Rows(intMatTnALoop).Item("EstimatedDt") = dtEstimatedDt.AddDays(intAddDays)
            If Not blnCanPlanOnHoliday Then dtMatTnADtl.Rows(intMatTnALoop).Item("EstimatedDt") = FrontObject.GetWorkingDay(dtMatTnADtl.Rows(intMatTnALoop).Item("EstimatedDt"), -1)
            dtMatTnADtl.Rows(intMatTnALoop).Item("StartEstimatedDt") = dtMatTnADtl.Rows(intMatTnALoop).Item("EstimatedDt")
            ' -------------------------------------------------------------------------------

            ' -- Get Sub-Activity, if Applicable --------------------------------------------
            strMatSubActFirstID = "" : strMatSubActEstimatedDt = ""
            If InStr("__5__6__7__8__", "_" & Format(dtMatTnADtl.Rows(intMatTnALoop).Item("ActivityType"), "0") & "_") > 0 Then
                GetFirstSubActivity(dtMatTnADtl.Rows(intMatTnALoop), dtMatSubActDtl, strMatSubActFirstID, strMatSubActEstimatedDt)

                If Trim(strMatSubActFirstID) <> "" AndAlso Trim(strMatSubActEstimatedDt) = "" Then
                    If Not IsDBNull(dtMatTnADtl.Rows(intMatTnALoop).Item("StartEstimatedDt")) Then
                        strMatSubActEstimatedDt = CommonFxn.DateCheck.DateToString(dtMatTnADtl.Rows(intMatTnALoop).Item("StartEstimatedDt"))
                    Else
                        strMatSubActEstimatedDt = CommonFxn.DateCheck.DateToString(dtMatTnADtl.Rows(intMatTnALoop).Item("EstimatedDt"))
                    End If
                End If
            End If
            ' -------------------------------------------------------------------------------

            ' -- Identify Team / Responsibility ---------------------------------------------
            drPOTeam = dtPOTeam.Select("TeamTypeID = '" & Trim(dtMatTnADtl.Rows(intMatTnALoop).Item("ResponsibilityID")) & "'")
            If drPOTeam.Length > 0 Then
                strSubTeamID = Trim(drPOTeam(0).Item("TeamID"))
            Else : strSubTeamID = Trim(drContext.Item("MRTeam"))
            End If
            ' -------------------------------------------------------------------------------

            ' -- Save Material TnA Details --------------------------------------------------
            strNewRowID = CommonFxn.GenerateNewID("POTnA")
            strSQL = " INSERT INTO POTNA (pRowID, LocID, POItemDtlRowID, NotRqd, ItemType, MaterialID, AddOnInfo, ActivityID, " & _
                " StartsysEstimated, sysEstimated, StartEstimatedDt, EstimatedDt, StartActualDt, ActualDt, " & _
                " SubTeamType, SubTeamID, JointResponsibilityID, SubActDueID, SubActEstimatedDt, ReqdQty, " & _
                " recEnable, recDirty, recUser) " & _
                " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & drContext.Item("POItemDtlRowID") & "', 0, " & _
                " " & IIf(Trim(drPOTnA.Item("ActivityID1")) = "", "null", "'" & Trim(drPOTnA.Item("ActivityID1")) & "'") & ", " & _
                " " & IIf(Trim(drMat.Item("MaterialID")) = "", "null", "'" & Trim(drMat.Item("MaterialID")) & "'") & ", " & _
                " '" & Replace(Trim(drMat.Item("AddOnInfo")), "'", "''") & "', " & _
                " " & IIf(Trim(dtMatTnADtl.Rows(intMatTnALoop).Item("ActivityID")) = "", "null", "'" & Trim(dtMatTnADtl.Rows(intMatTnALoop).Item("ActivityID")) & "'") & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtMatTnADtl.Rows(intMatTnALoop).Item("StartEstimatedDt"), 1), 1) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtMatTnADtl.Rows(intMatTnALoop).Item("EstimatedDt"), 1), 1) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtMatTnADtl.Rows(intMatTnALoop).Item("StartEstimatedDt"), 1), 1) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtMatTnADtl.Rows(intMatTnALoop).Item("EstimatedDt"), 1), 1) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtMatTnADtl.Rows(intMatTnALoop).Item("StartActualDt"), 1), 1) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtMatTnADtl.Rows(intMatTnALoop).Item("ActualDt"), 1), 1) & ", " & _
                " '" & Trim(dtMatTnADtl.Rows(intMatTnALoop).Item("ResponsibilityID")) & "', " & _
                " " & IIf(Trim(strSubTeamID) = "", "null", "'" & Trim(strSubTeamID) & "'") & ", " & _
                " '" & Format(dtMatTnADtl.Rows(intMatTnALoop).Item("JointResponsibilityID"), "00") & "' , " & _
                " " & IIf(Trim(strMatSubActFirstID) = "", "null", "'" & Trim(strMatSubActFirstID) & "'") & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(strMatSubActEstimatedDt, 1) & ", " & _
                " " & dblReqdQty & ", " & _
                " 1, 1, '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
            ' -------------------------------------------------------------------------------
        Next
        ' ====================================================================================================

        Return True
    End Function

    Public Function LoadStyleMaterial(ByVal strItemID As String, ByVal strMaterialType As String) As DataTable
        Dim strSql As String

        strSql = " Select ISNULL(cs.MaterialID,'') As MaterialID, ISNULL(mm.ItemDescr,'') as ComponentDescr, cs.SeqNo " & _
            " From ItemCostsheet cs " & _
            " Inner Join vwMaterialMst mm On mm.pRowID = cs.MaterialID " & _
            " Where cs.ComponentType = 1 And cs.ItemID = '" & Trim(strItemID) & "' " & _
            "           And ISNULL(Convert(int,mm.ItemTypeID),0) = " & Val(strMaterialType) & " " & _
            " Order by SeqNo, ComponentID "
        LoadStyleMaterial = CommonFxn.GetData(strSql).Tables(0)
    End Function

    Private Function GetFirstSubActivity(ByVal drPOTnA As DataRow, ByVal dtSubAct As DataTable, ByRef strSubActDueID As String, ByRef strSubActTgtDt As String) As Boolean

        strSubActDueID = "" : strSubActTgtDt = ""

        ' --- Get Sub Activity List for the Activity ------------------------------------
        Dim drSubAct() As DataRow
        drSubAct = dtSubAct.Select("ActivityID = '" & Trim(drPOTnA.Item("ActivityID")) & "' ", "SubActivityID")
        If drSubAct.Length < 1 Then Return True
        ' -------------------------------------------------------------------------------

        ' --- Get Sub Activity Master Row ID --------------------------------------------
        strSubActDueID = drSubAct(0).Item("SubActivityID")
        ' -------------------------------------------------------------------------------

        ' --- Calculate Target Date -----------------------------------------------------
        Dim dtTargetDt As Date
        Dim intTotalDaysReqd, intTotalDaysAvailable, intAddDays, intExtraDays As Integer

        intTotalDaysReqd = FrontObject.ComputeDataTable(dtSubAct, " SUM(DaysReqd)", "ActivityID = '" & Trim(drPOTnA.Item("ActivityID")) & "' ")
        intTotalDaysAvailable = CommonFxn.DateCheck.GetDatesDifference(drPOTnA.Item("StartEstimatedDt"), drPOTnA.Item("EstimatedDt"))

        intAddDays = drSubAct(0).Item("DaysReqd")
        intExtraDays = (intTotalDaysAvailable - intTotalDaysReqd)
        intExtraDays = (intExtraDays * intAddDays) / IIf(intTotalDaysReqd <= 0, 1, intTotalDaysReqd)
        intAddDays += intExtraDays

        dtTargetDt = drPOTnA.Item("StartEstimatedDt").AddDays(intAddDays)
        If CommonFxn.DateCheck.GetDatesDifference(drPOTnA.Item("StartEstimatedDt"), dtTargetDt) < 0 Then
            dtTargetDt = drPOTnA.Item("StartEstimatedDt")
        End If
        If CommonFxn.DateCheck.GetDatesDifference(drPOTnA.Item("StartEstimatedDt"), dtTargetDt) > 0 Then
            dtTargetDt = drPOTnA.Item("EstimatedDt")
        End If
        strSubActTgtDt = CommonFxn.DateCheck.DateToString(dtTargetDt, 1)
        ' -------------------------------------------------------------------------------

        Return True
    End Function
    Public Function GetFirstSubActivity(ByVal strActivityID As String, Optional ByVal iPOType As Integer = 0, Optional ByVal strActivityGenID As String = "") As String

        ' -- Get Sub Activity Template ----------------------
        strQry = " Select sAct.SubID " & _
            " From GenMst gdAct " & _
            " Inner Join sysData22 sAct On sAct.GenID='46' And Convert(int, sAct.MainID) = gdAct.numVal3 " & _
            " Where gdAct.GenID='" & IIf(Trim(strActivityGenID) = "", "045", Trim(strActivityGenID)) & "' " & _
            "       And gdAct.pGenRowID = '" & Trim(strActivityID) & "' " & _
            "       And Substring(sAct.SubID,1,1) = '" & IIf(iPOType > 50, "P", IIf(iPOType > 20, "S", "C")) & "' " & _
            " Order by sAct.SubID "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return ""
        ' ---------------------------------------------------

        Return ds.Tables(0).Rows(0).Item(0)
    End Function

#Region " POTnA Target Revision "
    Public Function CopyPOTnATargetRevision(ByVal strPOTnAID As String, ByVal strNewPOTnAID As String) As Boolean
        If String.IsNullOrEmpty(strPOTnAID) OrElse String.IsNullOrEmpty(strNewPOTnAID) Then Return False
        Dim intLoop As Integer
        Dim strQry, strNewRowID, strStartEstimatedDt, strEstimatedDt, strStartActualDt As String

        ' -------- Load TnA Target Revision Data ---------------------------
        strQry = " SELECT StartEstimatedDt, EstimatedDt, StartActualDt, recStatus, ExtnRemarks, " & _
            " recUser, recDt FROM POTnATargetRevision  " & _
            " Where POTnAID = '" & strPOTnAID & "' "
        ds = CommonFxn.GetData(strQry)
        If IsNothing(ds) OrElse ds.Tables.Count < 1 Then Return False
        '------------------------------------------------------------------

        ' -------- Insert Data --------------------------------------------
        For intLoop = 0 To ds.Tables(0).Rows.Count - 1
            strNewRowID = CommonFxn.GenerateNewID("POTnATargetRevision")
            strStartEstimatedDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intLoop).Item("StartEstimatedDt")))
            strEstimatedDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intLoop).Item("EstimatedDt")))
            strStartActualDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intLoop).Item("StartActualDt")))

            strQry = " INSERT INTO POTnATargetRevision ( pRowID, LocID, POTnAID, StartEstimatedDt, EstimatedDt, StartActualDt, " & _
                " recStatus, ExtnRemarks, recUser, recDt, recDirty, recEnable) " & _
                " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "','" & strNewPOTnAID & "', " & _
                "  " & strStartEstimatedDt & ", " & strEstimatedDt & ", " & strStartActualDt & ", " & _
                "  " & Val(ds.Tables(0).Rows(intLoop).Item("recStatus")) & ", " & _
                "  " & "'" & Replace(Trim(ds.Tables(0).Rows(intLoop).Item("ExtnRemarks")), "'", "''") & "', " & _
                " '" & IIf(Trim(Trim(ds.Tables(0).Rows(intLoop).Item("recUser"))) = "", CommonFxn.User.ID, Trim(ds.Tables(0).Rows(intLoop).Item("recUser"))) & "', " & _
                " " & IIf(Trim(ds.Tables(0).Rows(intLoop).Item("recDt")) = "", "getdate()", "'" & Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "dd/MMM/yyyy") & "'") & ", 1, 1) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        Next
        '------------------------------------------------------------------
        Return True
    End Function
#End Region

#Region " POTnA Sub Act Details "
    Public Function CopyPOTnASubActDtl(ByVal strPOTnAID As String, ByVal strNewPOTnAID As String) As Boolean
        If String.IsNullOrEmpty(strPOTnAID) OrElse String.IsNullOrEmpty(strNewPOTnAID) Then Return False
        Dim intLoop As Integer
        Dim strQry, strNewRowID, strSubActEstimatedDt, strSubActActualDt As String

        ' -------- Load POTnA Sub Act Details ----------------------------
        strQry = " SELECT SubActDueID, SubActEstimatedDt, SubActActualDt, SubActNextDueID, AddonRemarks, " & _
            " Remarks, recUser, recAddDt, recDt FROM POTnASubActDtl WHERE POTnAID = '" & strPOTnAID & "' "
        ds = CommonFxn.GetData(strQry)
        If IsNothing(ds) OrElse ds.Tables.Count < 1 Then Return False
        '------------------------------------------------------------------

        ' -------- Insert POTnA Sub Act Details ---------------------------
        For intLoop = 0 To ds.Tables(0).Rows.Count - 1

            ' -- Insert POTnA Sub Act To Database ------------------------------
            strNewRowID = CommonFxn.GenerateNewID("POTnASubActDtl")
            strSubActEstimatedDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intLoop).Item("SubActEstimatedDt")))
            strSubActActualDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intLoop).Item("SubActActualDt")))

            If (Trim(ds.Tables(0).Rows(intLoop).Item("SubActDueID")) = "" OrElse Trim(ds.Tables(0).Rows(intLoop).Item("SubActNextDueID")) = "") Then Continue For


            strQry = " INSERT INTO POTnASubActDtl ( pRowID, LocID, POTnAID, SubActDueID, SubActEstimatedDt, SubActActualDt, " & _
                " SubActNextDueID, AddonRemarks, Remarks,  recUser, recAddDt, recDt, recDirty, recEnable) " & _
                " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "','" & strNewPOTnAID & "', " & _
                " '" & ds.Tables(0).Rows(intLoop).Item("SubActDueID") & "', " & _
                "  " & strSubActEstimatedDt & "," & strSubActActualDt & ", " & _
                " '" & ds.Tables(0).Rows(intLoop).Item("SubActNextDueID") & "', " & _
                " '" & Replace(ds.Tables(0).Rows(intLoop).Item("AddonRemarks"), "'", "''") & "', " & _
                " '" & Replace(ds.Tables(0).Rows(intLoop).Item("Remarks"), "'", "''") & "', " & _
                " '" & IIf(Trim(Trim(ds.Tables(0).Rows(intLoop).Item("recUser"))) = "", CommonFxn.User.ID, Trim(ds.Tables(0).Rows(intLoop).Item("recUser"))) & "', " & _
                " " & IIf(Trim(ds.Tables(0).Rows(intLoop).Item("recAddDt")) = "", "getdate()", "'" & Format(ds.Tables(0).Rows(intLoop).Item("recAddDt"), "dd/MMM/yyyy") & "'") & ", " & _
                " " & IIf(Trim(ds.Tables(0).Rows(intLoop).Item("recDt")) = "", "getdate()", "'" & Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "dd/MMM/yyyy") & "'") & ", 1, 1) "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        Next
        '------------------------------------------------------------------
        Return True
    End Function
#End Region

#Region " POTnA Check List "
    Public Function CopyPOTnACheckList(ByVal strPOTnAID As String, ByVal strNewPOTnAID As String) As Boolean
        If String.IsNullOrEmpty(strPOTnAID) OrElse String.IsNullOrEmpty(strNewPOTnAID) Then Return False
        Dim intLoop As Integer
        Dim strQry, strNewRowID, strDiscussDt, strDoneDt As String

        ' -------- Load POTnA Check List Details --------------------------
        strQry = " SELECT DiscussDt, DoneDt, ISNULL(CheckListID,'') As CheckListID, CheckListDs, Remarks, " & _
            " recUser, recAddDt, recDt FROM POTnACheckList WHERE POTnAID = '" & strPOTnAID & "' "
        ds = CommonFxn.GetData(strQry)
        If IsNothing(ds) OrElse ds.Tables.Count < 1 Then Return False
        '------------------------------------------------------------------

        ' -------- Insert Into POTnA Check List Details -------------------
        For intLoop = 0 To ds.Tables(0).Rows.Count - 1
            strNewRowID = CommonFxn.GenerateNewID("POTnACheckList")
            strDiscussDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intLoop).Item("DiscussDt")))
            strDoneDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intLoop).Item("DoneDt")))

            strQry = " INSERT INTO POTnACheckList ( pRowID, LocID, POTnAID, DiscussDt, DoneDt, CheckListID, CheckListDs, " & _
                " Remarks, recUser, recAddDt, recDt, recDirty, recEnable) " & _
                " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "','" & strNewPOTnAID & "', " & _
                "  " & strDiscussDt & ", " & strDoneDt & ", " & _
                "  " & IIf(Trim(ds.Tables(0).Rows(intLoop).Item("CheckListID")) = "", "NULL", "'" & ds.Tables(0).Rows(intLoop).Item("CheckListID") & "'") & ", " & _
                " '" & Replace(ds.Tables(0).Rows(intLoop).Item("CheckListDs"), "'", "''") & "', " & _
                " '" & Replace(ds.Tables(0).Rows(intLoop).Item("Remarks"), "'", "''") & "', " & _
                " '" & IIf(Trim(Trim(ds.Tables(0).Rows(intLoop).Item("recUser"))) = "", CommonFxn.User.ID, Trim(ds.Tables(0).Rows(intLoop).Item("recUser"))) & "', " & _
                " " & IIf(Trim(ds.Tables(0).Rows(intLoop).Item("recAddDt")) = "", "getdate()", "'" & Format(ds.Tables(0).Rows(intLoop).Item("recAddDt"), "dd/MMM/yyyy") & "'") & ", " & _
                " " & IIf(Trim(ds.Tables(0).Rows(intLoop).Item("recDt")) = "", "getdate()", "'" & Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "dd/MMM/yyyy") & "'") & ", 1, 1) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        Next
        '------------------------------------------------------------------
        Return True
    End Function
#End Region

#Region " Production Feedback "
    Public Function CopyProductionFeedback(ByVal strPOTnAID As String, ByVal strNewPOTnAID As String) As Boolean
        If String.IsNullOrEmpty(strPOTnAID) OrElse String.IsNullOrEmpty(strNewPOTnAID) Then Return False
        Dim intLoop As Integer
        Dim strQry, strNewRowID, strProductionDt As String

        ' -------- Load Production Feedback Details -----------------------
        strQry = " SELECT ProductionDt, ISNULL(SizeID,'') As SizeID, ProdQty, ProdRate, ProdRemarks, " & _
            " recUser, recAddDt, recDt FROM ProductionFeedback WHERE POTnAID = '" & strPOTnAID & "' "
        ds = CommonFxn.GetData(strQry)
        If IsNothing(ds) OrElse ds.Tables.Count < 1 Then Return False
        '------------------------------------------------------------------

        ' -------- Insert Into Production Feedback Details ----------------
        For intLoop = 0 To ds.Tables(0).Rows.Count - 1
            strNewRowID = CommonFxn.GenerateNewID("ProductionFeedback")
            strProductionDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intLoop).Item("ProductionDt")))
            If Trim(strProductionDt) = "" Then Continue For

            strQry = " INSERT INTO ProductionFeedback (pRowID, LocID, POTnAID, ProductionDt, SizeID, ProdQty, ProdRate, " & _
                " ProdRemarks, recUser, recAddDt, recDt, recDirty, recEnable) " & _
                " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "','" & strNewPOTnAID & "', " & _
                "  " & strProductionDt & ", " & _
                "  " & IIf(Trim(ds.Tables(0).Rows(intLoop).Item("SizeID")) = "", "NULL", "'" & Trim(ds.Tables(0).Rows(intLoop).Item("SizeID")) & "'") & ", " & _
                "  " & Val(ds.Tables(0).Rows(intLoop).Item("ProdQty")) & ", " & Val(ds.Tables(0).Rows(intLoop).Item("ProdRate")) & ", " & _
                " '" & Replace(Trim(ds.Tables(0).Rows(intLoop).Item("ProdRemarks")), "'", "''") & "', " & _
                " '" & IIf(Trim(Trim(ds.Tables(0).Rows(intLoop).Item("recUser"))) = "", CommonFxn.User.ID, Trim(ds.Tables(0).Rows(intLoop).Item("recUser"))) & "', " & _
                " " & IIf(Trim(ds.Tables(0).Rows(intLoop).Item("recAddDt")) = "", "getdate()", "'" & Format(ds.Tables(0).Rows(intLoop).Item("recAddDt"), "dd/MMM/yyyy") & "'") & ", " & _
                " " & IIf(Trim(ds.Tables(0).Rows(intLoop).Item("recDt")) = "", "getdate()", "'" & Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "dd/MMM/yyyy") & "'") & ", 1, 1) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        Next
        '------------------------------------------------------------------
        Return True
    End Function
#End Region

#End Region

#Region " PO TnA - Update Production Status "
    Public Function UpdatePOTnAProductionDates(ByVal strUpPoTnARowID As String, Optional ByVal blnActivityCompleted As Boolean = False) As Boolean
        Dim strSQL As String
        Dim dsUp As DataSet

        ' -- Get Production Feedback --------------------------
        strSQL = "Select ISNULL(Sum(ProdQty),0) As ProdQty, MIN(ProductionDt) As StartActualDt, Max(ProductionDt) As ActualDt " & _
            " From ProductionFeedback " & _
            " Where POTnaID = '" & Trim(strUpPoTnARowID) & "' "
        dsUp = CommonFxn.GetData(strSQL)
        ' -----------------------------------------------------

        ' -- Update PO TnA ------------------------------------
        If dsUp.Tables(0).Rows.Count > 0 Then
            strSQL = " Update POTnA Set ProdQty = " & dsUp.Tables(0).Rows(0).Item("ProdQty") & ", "
            If blnActivityCompleted And Not IsDBNull(dsUp.Tables(0).Rows(0).Item("ActualDt")) Then
                strSQL &= " ActualDt=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dsUp.Tables(0).Rows(0).Item("ActualDt"), intDtFormat), intDtFormat) & ", "
            Else
                strSQL &= " ActualDt=null, "
            End If
            If Not IsDBNull(dsUp.Tables(0).Rows(0).Item("StartActualDt")) Then
                strSQL &= " StartActualDt=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dsUp.Tables(0).Rows(0).Item("StartActualDt"), intDtFormat), intDtFormat) & " "
            Else
                strSQL &= " StartActualDt=null "
            End If
            strSQL &= " Where pRowID = '" & strUpPoTnARowID & "' "
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
        End If
        ' -----------------------------------------------------
        Return True
    End Function
    Public Function UpdatePOItemProductionQty(ByVal strUpPOItemDtlID As String) As Boolean
        Dim intUpLoop As Integer
        Dim strSQL, strUpPOTnARowID, strTnAEndDt As String
        Dim dblProdQty, dblProdCost As Object
        Dim dsUp As DataSet

        ' ============= Validate PO TnA ================================================================
        ' -- Load PO TnA - Production Details -----------------
        strSQL = "Select POTnA.pRowID, POTnA.ActualDt " & _
            " From POTnA " & _
            " Inner Join GenMst gdAct on gdAct.GenID = '045' And gdAct.pGenRowID = POTnA.ActivityID " & _
            " Where POTnA.PoItemDtlRowID = '" & Trim(strUpPOItemDtlID) & "' And POTnA.recEnable = 1 " & _
            "           And gdAct.numVal3 = 3 " & _
            " Order by POTnA.EstimatedDt, POTnA.pRowID "
        strSQL &= "          " & Chr(253) & "         " & _
            " SELECT Max(POTnA.EstimatedDt) as EndDt FROM POTnA " & _
            " INNER Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = POTnA.ActivityID " & _
            " WHERE POTnA.POItemDtlRowID = '" & Trim(strUpPOItemDtlID) & "' AND ISNULL(gd.numVal6,0) < 5 And POTnA.recEnable = 1"
        dsUp = CommonFxn.GetData(strSQL)

        strTnAEndDt = "null"
        If dsUp.Tables(1).Rows.Count > 0 Then
            strTnAEndDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dsUp.Tables(1).Rows(0).Item("EndDt"), intDtFormat), intDtFormat)
        End If
        ' -----------------------------------------------------

        ' -- If Any Production Activity is Pending ------------
        If dsUp.Tables(0).Rows.Count < 1 Or dsUp.Tables(0).Select("ActualDt is null").Length > 0 Then
            strSQL = " Update POItemDtlSizeDtl Set ProdQty = 0 " & _
                " Where POItemDtlID = '" & Trim(strUpPOItemDtlID) & "' "
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False

            strSQL = " Update POItemDtl Set ProdQty = 0, EndDt = " & strTnAEndDt & " " & _
                " Where pRowID = '" & Trim(strUpPOItemDtlID) & "' "
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
            Return True
        End If
        ' -----------------------------------------------------

        ' -- Pick Last Production Activity --------------------
        strUpPOTnARowID = dsUp.Tables(0).Rows(dsUp.Tables(0).Rows.Count - 1).Item("pRowID")
        ' -----------------------------------------------------
        ' ==============================================================================================

        ' ============= Load Data ======================================================================
        ' -- Load Production Feedback for the said TnA --------
        strSQL = "Select ISNULL(SizeID,'') As SizeID, ISNULL(Sum(ProdQty),0) As ProdQty, ISNULL(Sum(ProdQty*ProdRate),0) As ProdCost " & _
            " From ProductionFeedback " & _
            " Where POTnaID = '" & Trim(strUpPOTnARowID) & "' " & _
            " Group by ISNULL(SizeID,'') "
        ' -----------------------------------------------------

        ' -- Load PO Item Size Details ------------------------
        strSQL &= "          " & Chr(253) & "         " & _
            " Select ISNULL(POItemDtlSizeDtl.pRowID,'') As POItemDtlSizeDtlID, ISNULL(POItemDtlSizeDtl.ItemSizeID,'') As ItemSizeID " & _
            " From POItemDtl " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " Left join POItemHdrSizeDtl On POItemHdrSizeDtl.POItemHdrID = POItemHdr.pRowID " & _
            " Inner join POItemDtlSizeDtl On POItemDtlSizeDtl.POItemHdrID = POItemDtl.POItemHdrID " & _
            " 	                            And POItemDtlSizeDtl.POItemDtlID = POItemDtl.pRowID " & _
            " 	                            And ISNULL(POItemDtlSizeDtl.SetSizeID,'') = ISNULL(POItemHdrSizeDtl.SizeID,'') " & _
            " Where POItemDtl.pRowID = '" & Trim(strUpPOItemDtlID) & "' " & _
            " Group by ISNULL(POItemDtlSizeDtl.pRowID,''), ISNULL(POItemDtlSizeDtl.ItemSizeID,'') "
        ' -----------------------------------------------------
        dsUp = CommonFxn.GetData(strSQL)
        ' ==============================================================================================

        ' ============= Update Production Status =======================================================
        ' -- Update PO Item Size Details ----------------------
        For intUpLoop = 0 To dsUp.Tables(1).Rows.Count - 1
            If Trim(dsUp.Tables(1).Rows(intUpLoop).Item("POItemDtlSizeDtlID")) <> "" Then
                dblProdQty = dsUp.Tables(0).Compute("Sum(ProdQty)", "SizeID = '" & Trim(dsUp.Tables(1).Rows(intUpLoop).Item("ItemSizeID")) & "' ")
                If IsDBNull(dblProdQty) Then dblProdQty = 0
                dblProdCost = dsUp.Tables(0).Compute("Sum(ProdCost)", "SizeID = '" & Trim(dsUp.Tables(1).Rows(intUpLoop).Item("ItemSizeID")) & "' ")
                If IsDBNull(dblProdCost) Then dblProdCost = 0
                If dblProdQty > 0 Then dblProdCost /= dblProdQty

                strSQL = " Update POItemDtlSizeDtl Set ProdQty = " & dblProdQty & ", ProdCost = " & dblProdCost & " " & _
                    " Where pRowID = '" & Trim(dsUp.Tables(1).Rows(intUpLoop).Item("POItemDtlSizeDtlID")) & "' "
                If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
            End If
        Next
        ' -----------------------------------------------------

        ' -- Update PO Item Details ---------------------------
        dblProdQty = dsUp.Tables(0).Compute("Sum(ProdQty)", "1=1")
        If IsDBNull(dblProdQty) Then dblProdQty = 0
        dblProdCost = dsUp.Tables(0).Compute("Sum(ProdCost)", "1=1")
        If IsDBNull(dblProdCost) Then dblProdCost = 0
        If dblProdQty > 0 Then dblProdCost /= dblProdQty

        strSQL = " Update POItemDtl Set ProdQty = " & dblProdQty & ", ProdCost = " & dblProdCost & ", EndDt = " & strTnAEndDt & " " & _
            " Where pRowID = '" & Trim(strUpPOItemDtlID) & "' "
        If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
        ' -----------------------------------------------------
        ' ==============================================================================================

        Return True
    End Function
#End Region

#Region " Get Commission %age "
    Public Function GetCommissionPage(ByVal strAssoMainID As String, ByVal strAssoID As String, ByVal strDeptID As String, ByVal strProdID As String) As Double
        strQry = " Select dbo.GetCommissionPage('" & strAssoMainID & "', " & _
                " " & IIf(Trim(strAssoID) = "", "null", "'" & Trim(strAssoID) & "'") & ", " & _
                " " & IIf(Trim(strDeptID) = "", "null", "'" & Trim(strDeptID) & "'") & ", " & _
                " " & IIf(Trim(strProdID) = "", "null", "'" & Trim(strProdID) & "'") & " ) As CommissionPage "
        ds = CommonFxn.GetData(strQry)

        If ds.Tables(0).Rows.Count > 0 Then
            Return ds.Tables(0).Rows(0).Item("CommissionPage")
        End If
        Return 0
    End Function
#End Region

#Region " Update Comment "
    Public Function CopyComments(ByVal strContextType As String, ByVal strContextID As String, ByVal strNewContextID As String) As Boolean
        Dim intLoop As Integer
        Dim strQry As String

        ' -------- Load Comment -------------------------------------------
        strQry = " Select Description, Attachment, AttachmentExtn, CommentHTML, recUser, recDt From Comment " & _
            " Where ContextType = '" & strContextType & "' And ContextID = '" & strContextID & "' "
        ds = CommonFxn.GetData(strQry)
        '------------------------------------------------------------------

        ' -------- Insert Comment -----------------------------------------
        For intLoop = 0 To ds.Tables(0).Rows.Count - 1
            If Not InsertComment(strContextType, strNewContextID, ds.Tables(0).Rows(intLoop).Item("Description"), ds.Tables(0).Rows(intLoop).Item("CommentHTML"), ds.Tables(0).Rows(intLoop).Item("Attachment"), ds.Tables(0).Rows(intLoop).Item("AttachmentExtn"), ds.Tables(0).Rows(intLoop).Item("recUser"), Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "dd/MMM/yyyy")) Then
                Return False
            End If
        Next
        '------------------------------------------------------------------
        Return True
    End Function
    Public Function InsertComment(ByVal strContextType As String, ByVal strContextID As String, ByVal strCommentText As String, Optional ByVal strCommentHTML As String = "", Optional ByVal strAttachment As String = "", Optional ByVal strAttachmentExtn As String = "", Optional ByVal strUser As String = "", Optional ByVal strDateTime As String = "") As Boolean
        Dim strQry, strNewRowID, strLogRowID As String

        If Trim(strCommentHTML) = "" Then strCommentHTML = strCommentText
        ' -- Upload Comments to the Database ---------------------------------
        strNewRowID = CommonFxn.GenerateNewID("Comment")
        strQry = "Insert into Comment ( pRowID, LocID, ContextID, ContextType, " & _
            " Description, CommentHTML, Attachment, AttachmentExtn, " & _
            " recDt, recUser, recEnable) " & _
            " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
            " '" & strContextID & "', '" & strContextType & "'," & _
            " '" & Trim(Replace(strCommentText, "'", "''")) & "', " & _
            " '" & Trim(Replace(strCommentHTML, "'", "''")) & "', " & _
            " '" & Trim(Replace(strAttachment, "'", "''")) & "', " & _
            " '" & Trim(Replace(strAttachmentExtn, "'", "''")) & "', " & _
            " " & IIf(Trim(strDateTime) = "", "getdate()", "'" & strDateTime & "'") & ", " & _
            " '" & IIf(Trim(strUser) = "", CommonFxn.User.ID, strUser) & "', 1)"
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

        ' -- Mark Comments as Viewed by me -----------------------------------
        strLogRowID = CommonFxn.GenerateNewID("CommentLog")
        strQry = "Insert into CommentLog (pRowID, LocID, CommentHdrID, recDt, recUser) " & _
            " Values( '" & strLogRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
            " '" & strNewRowID & "', " & IIf(Trim(strDateTime) = "", "getdate()", "'" & strDateTime & "'") & ", " & _
            " '" & IIf(Trim(strUser) = "", CommonFxn.User.ID, strUser) & "')"
        CommonFxn.ExecuteQuery(strQry)
        ' --------------------------------------------------------------------
        Return True
    End Function
    Public Function DeleteComment(ByVal strContextType As String, ByVal strContextID As String, Optional ByVal strCommentRowID As String = "") As Boolean
        Dim strWhere As String

        strWhere = " ContextType = '" & strContextType & "' " & _
            " And ContextID = '" & strContextID & "' " & _
            " " & IIf(Trim(strCommentRowID) <> "", " And pRowID = '" & strCommentRowID & "' ", "") & " "

        '------------ Comments Attention Log ---------------------------------
        strQry = "Delete CommentAttention " & _
            " Where CommentAttention.CommentID in (Select Comment.pRowID " & _
            "           From Comment Where Comment.pRowID = CommentAttention.CommentID And " & strWhere & " ) "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

        ' -- Delete Comment Log ----------------------------------------------
        strQry = "Delete CommentLog " & _
            " Where CommentLog.CommentHdrID in (Select Comment.pRowID " & _
            "           From Comment Where Comment.pRowID = CommentLog.CommentHdrID And " & strWhere & " ) "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' --------------------------------------------------------------------

        ' -- Delete Comments -------------------------------------------------
        strQry = "Delete Comment Where 1=1 And " & strWhere & " "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' --------------------------------------------------------------------

        Return True
    End Function

    Public Enum CommentUnreadEnum
        All = 1
        UnreadOnly = 6
        ReadByMeOnly = 7
    End Enum
    Public Enum CommentForEnum
        Anybody = 1
        ForMeOnly = 6
    End Enum
    Public Function GetCommentStats(ByVal ContextType As String, ByVal ContextID As String, Optional ByVal UserID As String = "", Optional ByVal CommentUnread As CommentUnreadEnum = CommentUnreadEnum.All, Optional ByVal CommentFor As CommentForEnum = CommentForEnum.Anybody, Optional ByVal CheckAttn As Boolean = True) As Integer
        Dim strSql As String

        '' Return 0

        If Trim(UserID) = "" Then UserID = CommonFxn.User.ID

        strSql = " Select Count(*) from Comment c1 " & _
            " Where c1.ContextType = '" & ContextType & "' And c1.ContextID = '" & ContextID & "' "

        If CommentUnread <> CommentUnreadEnum.All Or CommentFor = CommentForEnum.ForMeOnly Then
            strSql &= " And c1.pRowID " & IIf(CommentUnread = CommentUnreadEnum.ReadByMeOnly, "in", "not in") & " " & _
                " (Select cl1.CommentHdrID From CommentLog cl1 " & _
                "           Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') "
        End If

        If CommentFor = CommentForEnum.ForMeOnly Then
            If CheckAttn Then
                strSql &= " And dbo.GetCommentAttention(c1.pRowID,'" & UserID & "')  > 0 "
                'strSql &= " And ( " & _
                '    "               ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
                '    "           OR " & _
                '    " 	            ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & UserID & "') ) " & _
                '    "           ) "
            End If
        End If

        ds = CommonFxn.GetData(strSql)
        GetCommentStats = ds.Tables(0).Rows(0).Item(0)
        '------------------------------------------------------------

    End Function

    Public Function POTnAHasComments(ByVal POItemDtlID As String, Optional ByVal UserID As String = "", Optional ByVal CommentUnread As CommentUnreadEnum = CommentUnreadEnum.All, Optional ByVal CommentFor As CommentForEnum = CommentForEnum.Anybody) As Integer
        Dim strSql As String

        Return 0

        If Trim(UserID) = "" Then UserID = CommonFxn.User.ID

        strSql = " Select Count(*) from Comment c1 " & _
            " Inner Join POTnA on POTnA.pRowID = c1.ContextID And POTnA.POItemDtlRowID = '" & POItemDtlID & "' " & _
            " Where c1.ContextType = '41' "

        If CommentUnread <> CommentUnreadEnum.All Or CommentFor = CommentForEnum.ForMeOnly Then
            strSql &= " And c1.pRowID " & IIf(CommentUnread = CommentUnreadEnum.ReadByMeOnly, "in", "not in") & " " & _
                " (Select cl1.CommentHdrID From CommentLog cl1 " & _
                "           Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') "
        End If

        If CommentFor = CommentForEnum.ForMeOnly Then
            strSql &= " And dbo.GetCommentAttention(c1.pRowID,'" & UserID & "')  > 0 "
            '    strSql &= " And ( " & _
            '        "               ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
            '        "           OR " & _
            '        " 	            ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & UserID & "') ) " & _
            '        "           ) "
        End If

        ds = CommonFxn.GetData(strSql)
        Try
            POTnAHasComments = ds.Tables(0).Rows(0).Item(0)
        Catch ex As Exception
            POTnAHasComments = 0
        End Try
        '------------------------------------------------------------

    End Function
    Public Function GetCommentIcon(ByVal ContextType As String, ByVal ContextID As String, ByRef Comments As Integer, ByRef UnreadComments As Integer, Optional ByVal UserID As String = "", Optional ByVal CheckAttn As Boolean = True) As String
        Dim strCommentIcon As String

        Comments = 0 : UnreadComments = 0
        If Trim(UserID) = "" Then UserID = CommonFxn.User.ID
        strCommentIcon = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"

        Comments = GetCommentStats(ContextType, ContextID, UserID, POClass.CommentUnreadEnum.All, POClass.CommentForEnum.Anybody)

        If Comments < 1 Then
            strCommentIcon &= "clipempty.gif"
        Else
            UnreadComments = GetCommentStats(ContextType, ContextID, UserID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.ForMeOnly)
            If UnreadComments > 0 Then
                strCommentIcon &= "clipred.gif"
            Else
                strCommentIcon &= "clip.gif"
            End If
        End If

        Return strCommentIcon
    End Function
    Public Function GetCommentText(ByVal ContextType As String, ByVal ContextID As String, ByRef CommentStyle As String, Optional ByVal UserID As String = "", Optional ByVal CheckAttn As Boolean = True) As String
        Dim intAllCommentCount, intUnreadComment As Integer
        Dim strCommText As String

        strCommText = "" : CommentStyle = "questions"

        intAllCommentCount = GetCommentStats(ContextType, ContextID, CommonFxn.User.ID, POClass.CommentUnreadEnum.All, POClass.CommentForEnum.Anybody)
        If intAllCommentCount > 0 Then
            intUnreadComment = GetCommentStats(ContextType, ContextID, CommonFxn.User.ID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.ForMeOnly)
            If intUnreadComment > 0 Then
                strCommText &= Format(intUnreadComment, "#") & " of "
                CommentStyle = "ErrorMessage"
            End If
            strCommText &= Format(intAllCommentCount, "#") & " "
            CommentStyle &= " Bold"
        End If
        strCommText &= "Comments"

        Return strCommText
    End Function

    Public Function GetCommentContext(ByVal strContextType As String, ByVal strContextID As String) As String
        Dim strQry As String
        Dim TempDataSet As DataSet = Nothing

        Select Case (strContextType)

            Case "01", "02", "81", "82"             'For Customer,Vendor,GenralAddressBook,PersonalAddressBook
                strQry = "Select Displayname  as Display_Name " & _
                    " From AssoHeader where pRowID='" & strContextID & "' " & _
                    "   And AssociateTypeID='" & strContextType & "' "
                TempDataSet = CommonFxn.GetData(strQry)

            Case "11"
                strQry = "Select ISNULL(Itm.ItemNo,'') As Code,ISNULL(GenP.MainDescr,'') As Product, " & _
                     " ISNULL(Itm.ItemDescr, '') As Description " & _
                     " From ItemMst Itm " & _
                     " Left outer join GenMst GenP On Genp.pGenRowID = Itm.ProdID And GenP.GenID ='035'   " & _
                     " Where Itm.pRowID = '" & strContextID & "' "

                TempDataSet = CommonFxn.GetData(strQry)
                TempDataSet.Tables(0).Rows(0).Item("Code") = Left(TempDataSet.Tables(0).Rows(0).Item("Code"), 2) & Format(Val(Mid(TempDataSet.Tables(0).Rows(0).Item("Code"), 3)), "#")

            Case "41"
                strQry = "Select cust.DisplayName As Customer, ISNULL(AssContact.Name,'') As Buyer, " & _
                    " ISNULL(Dept.MainDescr,'') as Department, Vend.DisplayName As Vendor, " & _
                    " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As Buyer_PO_No, " & _
                    " POHdr.BuyerPODt As D_Buyer_PO_Date, POHdr.IIPONo As Temporary_PO_No, POHdr.recadddt as D_PO_Entry_Date, POHdr.ReciptDate As D_PO_Receipt_Date, " & _
                    " ISNULL(Team.TeamDescr,'') As Team, ISNULL(UMR.UserName,'') As MR, POItemHdr.DeliveryDt As D_Delivery_Date, " & _
                    " ISNULL(POItemHdr.ExtendedDt,ConfirmDelDt) As D_Extended_Delivery_Date, " & _
                    " ISNULL(POItemHdr.CustomerItemRef,'') As Customer_Item_Ref, ISNULL(POItemHdr.CustomerItemDescr,'') As Customer_Item_Description, " & _
                    " Itm.ItemNo As Item_Code, Itm.ItemDescr As Item_Description,  " & _
                    " ISNULL(gdDtlClr.MainDescr,'') As Color,POItemHdr.Qty As N_TotalQty, " & _
                    " ISNULL(POActivity.MainDescr,'') As Activity, Us.UserName As Responsibility, " & _
                    " ISNULL(POTna.ActualDt,POTna.EstimatedDt) as D_Actual_Date " & _
                    " From POTna POTnA " & _
                    " Inner Join POItemDtl  on   POItemDtl.pRowID =POTna.POItemDtlRowID  " & _
                    " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID  " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID  " & _
                    " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID  " & _
                    " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                    " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID  " & _
                    " Left Join SubTeamHDr STMR on STMR.pRowID = POHdr.MRTeam " & _
                    " Left Join UserMaster UMR on UMR.pUserID = STMR.HeadUserID  " & _
                    " Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010'  " & _
                    " Left join AssoContact AssContact on AssContact.pRowID=POHdr.BuyerID " & _
                    " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
                    "   And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = POHdr.DeptID " & _
                    " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                    " Left Join TeamHdr Team On  Team.pRowID = POHdr.TeamID " & _
                    " Inner Join GenMst POActivity on POActivity.pGenRowID=POTNA.ActivityID And POActivity.GenID='045' " & _
                    " Inner Join SubTeamHDr STH on STH.pRowID  = PoTnA.SubTeamID  " & _
                    " Inner Join USerMaster Us on Us.pUserID  = STH.HeadUserID  " & _
                    " Where POTna.pRowID ='" & strContextID & "'  "

                TempDataSet = CommonFxn.GetData(strQry)
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    TempDataSet.Tables(0).Rows(0).Item("Item_Code") = Trim(TempDataSet.Tables(0).Rows(0).Item("Item_Code"))
                Else
                    TempDataSet.Tables(0).Rows(0).Item("Item_Code") = FrontObject.removeZeros(TempDataSet.Tables(0).Rows(0).Item("Item_Code"), 2)
                    '' TempDataSet.Tables(0).Rows(0).Item("TemporaryPONo") = Trim(TempDataSet.Tables(0).Rows(0).Item("TemporaryPONo"))
                End If
            Case "51"
                strQry = "Select cust.DisplayName As Customer,ISNULL(AssContact.Name,'') As Buyer, " & _
                     " ISNULL(Dept.MainDescr,'') as Department, Vend.DisplayName As Vendor, " & _
                     " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As Buyer_PO_No, " & _
                     " POHdr.BuyerPODt As D_Buyer_PO_Date, POHdr.IIPONo As Temporary_PO_No, POHdr.recAddDt as D_PO_Entry_Date, POHdr.ReciptDate As D_PO_Receipt_Date, " & _
                     " ISNULL(Team.TeamDescr,'') As Team, ISNULL(UMR.UserName,'') As MR, " & _
                     " D_Delivery_Date = (Select max(POItemHdr.DeliveryDt) DeliveryDate from POItemHdr " & _
                     "          Inner Join POHdr on POHdr.pRowID=POItemHdr.POID " & _
                     "	        Where POHdr.pRowID='" & strContextID & "' ), " & _
                     " D_Extended_Delivery_Date = (Select ISNULL(max(POItemHdr.ExtendedDt),max(POItemHdr.ConfirmDelDt))  As Extended_Delivery_Date " & _
                     "          From POItemHdr   " & _
                     "          Inner Join POHdr on POHdr.pRowID=POItemHdr.POID " & _
                     "	        Where POHdr.pRowID='" & strContextID & "' ) " & _
                     " From POHdr POHdr " & _
                     " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                     " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID  " & _
                     " Left Join SubTeamHDr STMR on STMR.pRowID = POHdr.MRTeam " & _
                     " Left Join UserMaster UMR on UMR.pUserID = STMR.HeadUserID  " & _
                     " Left join AssoContact AssContact on AssContact.pRowID=POHdr.BuyerID " & _
                     " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
                     "   And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = POHdr.DeptID " & _
                     " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                     " Left Join TeamHdr Team On  Team.pRowID = POHdr.TeamID " & _
                     " Where POHdr.pRowID ='" & strContextID & "'  "

                TempDataSet = CommonFxn.GetData(strQry)
                '' TempDataSet.Tables(0).Rows(0).Item("TemporaryPONo") = Trim(TempDataSet.Tables(0).Rows(0).Item("TemporaryPONo"))

            Case "52"
                strQry = "Select cust.DisplayName As Customer,ISNULL(AssContact.Name,'') As Buyer, " & _
                     " ISNULL(Dept.MainDescr,'') as Department, Vend.DisplayName As Vendor, " & _
                     " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As Buyer_PO_No, " & _
                     "  POHdr.BuyerPODt As D_Buyer_PO_Date, POHdr.IIPONo As Temporary_PO_No, POHdr.recAddDt as D_PO_Entry_Date, POHdr.ReciptDate As D_PO_Receipt_Date, " & _
                     " ISNULL(Team.TeamDescr,'') As Team, ISNULL(UMR.UserName,'') As MR,  " & _
                     " POItemHdr.DeliveryDt As D_Delievery_Date, " & _
                     " ISNULL(POItemHdr.ExtendedDt, POItemHdr.ConfirmDelDt) As D_Extended_Delievery_Date," & _
                     " ISNULL(POItemHdr.CustomerItemRef,'') As Customer_Item_Ref, ISNULL(POItemHdr.CustomerItemDescr,'') As Customer_Item_Description, " & _
                     " ISNULL(itmSet.ItemNo,'') As Item_Code, ISNULL(Itm.ItemDescr,'') As Item_Description, " & _
                     " ISNULL(gdHdrClr.MainDescr,'') As Color_, ISNULL(POItemHdr.VendorItemRef,'') As Vendor_Item_Ref," & _
                     " ISNULL(POItemHdr.BarCodeCaption,'') as Bar_Code_Type,ISNULL(POItemHdr.UPCNo,'') As Bar_Code_No, " & _
                     " POItemHdr.Qty as N_Order_Qty " & _
                     " From POItemHdr " & _
                     " Left Join ItemMst Itm On Itm.pRowID = POItemHdr.ItemID " & _
                     " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID   " & _
                     " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID   " & _
                     " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID   " & _
                     " Left Join SubTeamHDr STMR on STMR.pRowID = POHdr.MRTeam   " & _
                     " Left Join UserMaster UMR on UMR.pUserID = STMR.HeadUserID   " & _
                     " Left Join ItemMst itmSet on itmSet.pRowID = POItemHdr.ItemID   " & _
                     " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010'   " & _
                     " Left join AssoContact AssContact on AssContact.pRowID=POHdr.BuyerID  " & _
                     " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID  " & _
                     "	And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = POHdr.DeptID  " & _
                     " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID  " & _
                     " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID  " & _
                     " Where POItemHdr.pRowID = '" & strContextID & "'"

                TempDataSet = CommonFxn.GetData(strQry)
                '' TempDataSet.Tables(0).Rows(0).Item("TemporaryPONo") = Trim(TempDataSet.Tables(0).Rows(0).Item("TemporaryPONo"))
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    TempDataSet.Tables(0).Rows(0).Item("Item_Code") = Trim(TempDataSet.Tables(0).Rows(0).Item("Item_Code"))
                Else
                    TempDataSet.Tables(0).Rows(0).Item("Item_Code") = FrontObject.removeZeros(TempDataSet.Tables(0).Rows(0).Item("Item_Code"), 3)
                End If
            Case "66"
                strQry = "Select ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Ven.DisplayName,'') as Vendor,  " & _
                    " Inv.InvNo As Invoice_No, Inv.InvDt As D_Invoice_Date, ISNULL(Awb.AWBNo,'') As BL_AWB_No, " & _
                    " Awb.AWBDate As D_BL_AWB_Date, ISNULL(ULR.UserName,'') As LR " & _
                    " From InvoiceHdr Inv  " & _
                    " Left Join AssoHeader Cust On Cust.pRowID = Inv.CustomerID  " & _
                    " Left Join AssoHeader Ven On Ven.pRowID = Inv.VendorID   " & _
                    " Left Join VesselAWBDtl Awb On Awb.pRowID = Inv.AWBNo   " & _
                    " Left Join SubTeamHDr STLR on STLR.pRowID = Inv.LRID  " & _
                    " Left Join UserMaster ULR on ULR.pUserID = STLR.HeadUserID  " & _
                    " Where Inv.pRowID = '" & strContextID & "'"

                TempDataSet = CommonFxn.GetData(strQry)

            Case "67"
                strQry = "Select ISNULL(VH.VesselDescr,'') as Vessel,  GMShip.Maindescr as Ship_Via, " & _
                    " VH.ETD As D_ETD, VH.ETA As D_ETA, ISNULL(GMLoad.MainDescr,'') as Port_Of_Loading,   " & _
                    " ISNULL(GMDisc.MainDescr,'') as Port_Of_Discharge, ULR.UserName As LR,ISNULL(gds.Maindescr,'') as Service_Provider " & _
                    " From VesselHeader VH  " & _
                    " Left join GenMst GMShip On GMShip.GenID = '175' And GMShip.pGenRowID = VH.ShipViaID   " & _
                    " Left join GenMst GMLoad On GMLoad.GenID = '177' And GMLoad.pGenRowID = VH.PortLoadingID  " & _
                    " Left join GenMst GMDisc On GMDisc.GenID = '177' And GMDisc.pGenRowID = VH.PortDischargeID  " & _
                    " Left outer join UserMaster um On um.pUserID = VH.recUser  " & _
                    " Left outer join UserMaster umAdd On umAdd.pUserID = VH.recAddUser " & _
                    " Left Join gdserviceprovider gds on gds.pGenRowID = VH.ServiceProviderID " & _
                    " Left Join SubTeamHDr STLR on STLR.pRowID = VH.LRTeamID  " & _
                    " Left Join UserMaster ULR on ULR.pUserID = STLR.HeadUserID  " & _
                    " Where VH.pRowID = '" & strContextID & "' "

                TempDataSet = CommonFxn.GetData(strQry)

            Case "68"
                strQry = "Select ISNULL(Cust.DisplayName,'') as Customer,  ISNULL(Ven.DisplayName,'') as Vendor," & _
                    " InvoiceHdr.InvNo As Invoice_No, InvoiceHdr.InvDT as D_Invoice_Date,VesselAWBDtl.AWBNo as BL_AWB_No," & _
                    " VesselAWBDtl.AWBDate As D_BL_AWB_Date, ISNULL(lrST.UserName,'') as LR    " & _
                    " From InvoiceHdr " & _
                    " Inner Join AssoHeader Cust On Cust.pRowID = InvoiceHdr.CustomerID   " & _
                    " Inner Join AssoHeader Ven On Ven.pRowID = InvoiceHdr.VendorID   " & _
                    " Left Join SubTeamHeader lrST on lrST.pRowID = InvoiceHdr.LRID    " & _
                    " Inner Join VesselAWBDtl On VesselAWBDtl.pRowID = InvoiceHdr.AWBNO  " & _
                    " Where InvoiceHdr.pRowID='" & strContextID & "' "

                TempDataSet = CommonFxn.GetData(strQry)

            Case "69"
                strQry = "Select ISNULL(Asso.DisplayName,'') As Customer, ISNULL(AssContact.DisplayName,'') As Buyer, " & _
                    " ISNULL(Dept.Maindescr,'') As Department, ISNULL(Ven.DisplayName,'') As Vendor, " & _
                    " ISNULL(Hdr.OwnNo, '') as Temporary_Claim_No," & _
                    " Convert(varchar(max), dbo.GetClaimItemRefString(Hdr.pRowID) ) As Customer_Item_Ref, " & _
                    " Convert(varchar(max), dbo.GetClaimPORefString(Hdr.pRowID) ) As Claim_Against_POs, " & _
                    " Convert(varchar(max), dbo.GetClaimInvoiceRefString(Hdr.pRowID) ) As Claim_Against_Invoices " & _
                    " From ClaimHdr Hdr   " & _
                    " Left Join AssoHeader Asso On Asso.pRowID = Hdr.CustomerID   " & _
                    " Left Join AssoHeader Ven On Ven.pRowID = Hdr.VendorID   " & _
                    " Left join AssoContact AssContact on AssContact.pRowID=Hdr.BuyerID  " & _
                    " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Asso.AssociateTypeID  " & _
                    " And BuyDept.AssoID = Asso.pRowID And BuyDept.pRowID = Hdr.DepartmentID " & _
                    " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID  " & _
                    " Where Hdr.pRowID = '" & strContextID & "' "

                TempDataSet = CommonFxn.GetData(strQry)

            Case "61"
                strQry = "Select ISNULL(Cust.DisplayName,'') as Customer, ISNULL(AssCon.DisplayName,'') As Buyer, " & _
                    " ISNULL(Dept.MainDescr,'') as Department, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                    " ISNULL(gdSeason.MainDescr,'') as Season, SmplR.pRowID as Sample_Request_No," & _
                    " SmplR.RqstDT As D_Sample_Request_Date, ISNULL(Team.TeamDescr,'') as Team,  ISNULL(umMR.UserName,'') as MR, " & _
                    " ISNULL(SmplR.CustRefNo,'') As Customer_Item_Ref, ISNULL(SmplR.VenRefNo,'') As Vendor_Item_Ref, " & _
                    " ISNULL(ItemMst.ItemNo,'') As Item_Code,ISNULL(SmplR.ItemDescr,'') As Item_Description, " & _
                    " ISNULL(GenColor.MainDescr,'') As Color, ISNULL(gdSz.SizeGroupDescr,'') As Size, " & _
                    " ISNULL(SmplR.UPC,'') As Bar_Code_Type, ISNULL(SmplR.UPCValue,'') As Bar_Code_No  " & _
                    " From SampleRqstHdr SmplR   " & _
                    " Inner Join ItemMst ItemMst On ItemMst.pRowID = SmplR.ItemID   " & _
                    " Left Join GenSizeGroupMst gdSz on gdSz.pRowID = SmplR.SizeID " & _
                    " Left Join SubTeamHeader umMR on umMR.pRowID = SmplR.MRTeam   " & _
                    " Left Join AssoHeader Cust On Cust.pRowID = SmplR.CustomerID   " & _
                    " Left Join AssoHeader Ven On Ven.pRowID = SmplR.VendorID   " & _
                    " Left Join AssoContact AssCon on AssCon.pRowID=SmplR.CustBuyerID " & _
                    " Left Join GenMst gdSeason on gdSeason.GenID = '005' And gdSeason.pGenRowID = SmplR.SeasonID " & _
                    " Left Join TeamHdr Team On Team.pRowID = SmplR.TeamID   " & _
                    " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID              " & _
                    "   And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SmplR.CustDeptID   " & _
                    " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID   " & _
                    " Left Join GenMst GenColor On GenColor.pGenRowID = SmplR.ColorID    " & _
                    " Where SmplR.pRowID = '" & strContextID & "' "

                TempDataSet = CommonFxn.GetData(strQry)
                TempDataSet.Tables(0).Rows(0).Item("Sample_Request_No") = FrontObject.removeZeros(TempDataSet.Tables(0).Rows(0).Item("Sample_Request_No"), 3)
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    TempDataSet.Tables(0).Rows(0).Item("Item_Code") = Trim(TempDataSet.Tables(0).Rows(0).Item("Item_Code"))
                Else
                    TempDataSet.Tables(0).Rows(0).Item("Item_Code") = FrontObject.removeZeros(TempDataSet.Tables(0).Rows(0).Item("Item_Code"), 2)
                End If
            Case "71"
                Dim i As Integer
                Dim strBuildString, strPOString, strItemString As String
                strBuildString = "" : strPOString = "" : strItemString = ""

                strQry = "Select ISNULL(Cust.DisplayName,'') as Customer,ISNULL(Ven.DisplayName,'') as Vendor, " & _
                    " ISNULL(AssAddr.DisplayName,'') As Vendor_Location, ISNULL(gActivity.MainDescr,'') As Activity, " & _
                    " ISNULL(shQR.UserName,'') As QR,  " & _
                    " Case ISNULL(shQR.UserName,'') When ISNULL(sdQR.UserName,'') Then '' else ISNULL(sdQR.UserName,'') End As Inspector, " & _
                    " QRHdr.pRowID AS Inspection_No, QRHdr.InspectionDt As D_Inspection_Date, " & _
                    " ISNULL(sysStatus.MainDescr,'') As Status, '' As PO_Nos, '' As Item_Reference  " & _
                    " From QRFeedbackhdr QRHdr  " & _
                    " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID  " & _
                    " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID   " & _
                    " Left Join AssoAddress  AssAddr on AssAddr.pRowID=QRHdr.VendorAddress " & _
                    " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID   " & _
                    " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                    " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId " & _
                    " Left Join GenMst SampleSize On SampleSize.pGenRowID = QRHdr.SampleCodeID    " & _
                    " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                    " Where QRHdr.pRowID = '" & strContextID & "' "
                strQry &= "               " & Chr(253) & "                " & _
                    " Select ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                    "  ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef,ISNULL(DtlItm.ItemNo,'') As ItemNo, " & _
                    " ISNULL(genClr.MainDescr,'') As ColorDescrDtl " & _
                    " From QRPOItemDtl QRItem   " & _
                    " Inner Join QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID   " & _
                    " Inner Join POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID   " & _
                    " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID    " & _
                    " Inner Join POHdr PO on PO.pRowID = Hdr.POID   " & _
                    " Left Join POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID   " & _
                    " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID   " & _
                    " Left join gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID    " & _
                    " Left join GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010'   " & _
                    " Left join GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010'    " & _
                    " Left join SampleRqstHdr SmplRqstHdr On SmplRqstHdr.pRowID = QRItem.SampleRqstHdrlRowID   " & _
                    " Where QRItem.QRHdrID = '" & strContextID & "'   Order By QRItem.pRowID    "

                TempDataSet = CommonFxn.GetData(strQry)

                'To make PO And Item String

                For i = 0 To TempDataSet.Tables(1).Rows.Count - 1
                    If TempDataSet.Tables(1).Rows(i).Item("PONO") <> "" Then
                        If InStr(strPOString, TempDataSet.Tables(1).Rows(i).Item("PONO")) < 1 Then
                            strPOString &= IIf(Trim(strPOString) = "", "", ", ") & FrontObject.removeZeros(TempDataSet.Tables(1).Rows(i).Item("PONO"), 3)
                        End If
                    Else
                        If InStr(strPOString, TempDataSet.Tables(1).Rows(i).Item("IIPONo")) < 1 Then
                            strPOString &= IIf(Trim(strPOString) = "", "", ", ") & Trim(TempDataSet.Tables(1).Rows(i).Item("IIPONo"))
                        End If
                    End If
                    'Item String
                    If TempDataSet.Tables(1).Rows(i).Item("CustomerItemRef") <> "" Then
                        If InStr(strItemString, TempDataSet.Tables(1).Rows(i).Item("CustomerItemRef")) < 1 Then
                            strItemString &= IIf(Trim(strItemString) = "", "", ", ") & TempDataSet.Tables(1).Rows(i).Item("CustomerItemRef") & _
                                IIf(TempDataSet.Tables(1).Rows(i).Item("ColorDescrDtl") = "", "", "(" & Trim(TempDataSet.Tables(1).Rows(i).Item("ColorDescrDtl")) & ")")
                        End If
                    Else
                        If InStr(strItemString, FrontObject.removeZeros(TempDataSet.Tables(1).Rows(i).Item("ItemNo"), 2)) < 1 Then
                            strItemString &= IIf(Trim(strItemString) = "", "", ", ") & FrontObject.removeZeros(TempDataSet.Tables(1).Rows(i).Item("ItemNo"), 2) & _
                                 IIf(TempDataSet.Tables(1).Rows(i).Item("ColorDescrDtl") = "", "", "(" & Trim(TempDataSet.Tables(1).Rows(i).Item("ColorDescrDtl")) & ")")
                        End If
                    End If
                Next

                TempDataSet.Tables(0).Rows(0).Item("Inspection_No") = FrontObject.removeZeros(TempDataSet.Tables(0).Rows(0).Item("Inspection_No"), 3)
                TempDataSet.Tables(0).Rows(0).Item("PO_Nos") = Trim(strPOString)
                TempDataSet.Tables(0).Rows(0).Item("Item_Reference") = Trim(strItemString)

            Case "72"
                strQry = "Select CMHdr.Descr as Compliance_Name,ISNULL(Vendor.DisplayName,'') as Vendor, " & _
                    " ISNULL(AssAddr.DisplayName,'') As Vendor_Location, ISNULL(Cust.DisplayName,'') As Customer, " & _
                    " ISNULL(Auditor.UserName,'') as Auditor, ISNULL(SysAudit.Maindescr,'') As Audit_Type,  " & _
                    " ISNULL(ACHdr.Agency,'') as Agency " & _
                    " From AssoComplianceHeader ACHdr  " & _
                    " Inner Join AssoHeader Vendor on Vendor.pRowID = ACHdr.VendorID  " & _
                    " Left  Join AssoHeader Cust on Cust.pRowID=ACHdr.CustomerID " & _
                    " Inner Join SysData22 SysAudit on SysAudit.MainID=ACHdr.AuditTypeID and GenID='17' " & _
                    " Left Join AssoAddress  AssAddr on AssAddr.pRowID=ACHdr.LocationID " & _
                    " Inner Join ComplianceHeader CMHdr on CMHdr.pRowID=ACHdr.ComplianceID " & _
                    " Left Join UserMaster Auditor on Auditor.pUserID = ACHdr.AuditorID   " & _
                    " Where ACHdr.pRowID = '" & strContextID & "'    "

                TempDataSet = CommonFxn.GetData(strQry)

            Case "93", "92", "91"
                strQry = "Select "
                If strContextType = "91" Then    'Project Comments
                    strQry &= " PMHdr.ProjectDescr As Project_Name,Cust.DisplayName as Customer, " & _
                        " ISNULL(TeamHdr.TeamDescr,'') AS Team, '' As Activity_Group_Name, " & _
                        " '' As Activity,'' As Vendor_Name " & _
                        " From ProjectTrackerHdr PMHdr " & _
                        " Left Join TeamHdr on TeamHdr.pRowID=PMHdr.TeamID " & _
                        " Inner Join AssoHeader Cust on Cust.pRowID=PMHdr.CustomerID " & _
                        " Where PMHdr.pRowID='" & strContextID & "' "

                    TempDataSet = CommonFxn.GetData(strQry)

                ElseIf strContextType = "92" Then 'Project Type Activity Comment
                    strQry &= " ProjectTrackerHdr.ProjectDescr As Project_Name,Cust.DisplayName as Customer, " & _
                        " ISNULL(TeamHdr.TeamDescr,'') As Team, ISNULL(GrpActMst.GroupActivity,'') as Activity_Group_Name, " & _
                        " ProjectTrackerActivity.ActivityDesc As Activity, '' As Vendor_Name " & _
                        " From ProjectTrackerActivity " & _
                        " Inner Join ProjectTrackerHdr on ProjectTrackerHdr.ProwID=ProjectTrackerActivity.HdrID " & _
                        " Left Join TeamHdr on TeamHdr.pRowID=ProjectTrackerHdr.TeamID  " & _
                        " Inner Join AssoHeader Cust on Cust.pRowID=ProjectTrackerHdr.CustomerID " & _
                        " Left Join ProjectTrackerGroupActivityMst GrpActMst   On GrpActMst.pRowID = ProjectTrackerActivity.GroupActivityID " & _
                        "  And GrpActMst.HdrID = ProjectTrackerActivity.HdrID  " & _
                        " Where ProjectTrackerActivity.pRowID='" & strContextID & "'   "
                Else
                    strQry &= " pmhdr.ProjectDescr As Project_Name,Cust.DisplayName As Customer,ISNULL(TeamHdr.TeamDescr,'') As Team, " & _
                        " ISNULL(GrpActMst.GroupActivity,'') As Activity_Group_Name,PTAct.ActivityDesc As Activity,Asso.DisplayNAme As Vendor_Name " & _
                        " From ProjectTrackerVendorActivity venAct " & _
                        " Left Join ProjectTrackerVendor ven On ven.pRowID = venAct.VendorRowID  " & _
                        " Left Join AssoHeader Asso On Asso.pRowID = ven.VendorID  " & _
                        " Inner Join ProjectTrackerActivity PTAct on PTAct.pRowID=VenAct.ActivityID " & _
                        " Left Join ProjectTrackerGroupActivityMst GrpActMst            On GrpActMst.pRowID = PTAct.GroupActivityID " & _
                        " And GrpActMst.HdrID = PTAct.HdrID  " & _
                        " Inner Join ProjectTrackerHdr pmhdr on pmhdr.pRowID=venAct.HdrID " & _
                        " Left Join TeamHdr on TeamHdr.pRowID=pmhdr.TeamID  " & _
                        " Inner Join AssoHeader Cust on Cust.pRowID=pmhdr.CustomerID " & _
                        " Where venAct.pRowID='" & strContextID & "' "
                End If

                TempDataSet = CommonFxn.GetData(strQry)
            Case Else
                Return ""
        End Select
        GetCommentContext = BuildCommentContextString(TempDataSet.Tables(0), strContextType)
    End Function
    Private Function BuildCommentContextString(ByVal DataTable As DataTable, ByVal strContextType As String) As String
        Dim strQry As String
        Dim strParamDataSet As DataSet
        Dim strCretiria(), strParam, ColumnName As String
        Dim i As Integer

        'to Get Param String from sysdata22
        strQry = "Select SubDescr From sysdata22 " & _
            " Where GenID = '15' " & _
            "       And MainID = '" & IIf(InStr("__91__92__93__", "_" & strContextType & "_") > 0, "91", strContextType) & "' "
        strParamDataSet = CommonFxn.GetData(strQry)
        strCretiria = Split(strParamDataSet.Tables(0).Rows(0).Item("SubDescr"), "|")


        'To Build the caption String
        i = 0 : strParam = ""
        While i < DataTable.Columns.Count
            If strCretiria(i) = 1 Then
                ColumnName = DataTable.Columns(i).ColumnName
                If ColumnName.Substring(0, 2) = "D_" Then
                    If Not IsDBNull(DataTable.Rows(0).Item(ColumnName)) Then
                        strParam &= IIf(strParam = "", "", " ;") & Replace(ColumnName.Substring(2), "_", " ") & ":- " & CommonFxn.DateCheck.DateToString(DataTable.Rows(0).Item(ColumnName), intDtFormat)
                    End If
                ElseIf ColumnName.Substring(0, 2) = "N_" Then
                    If Val(DataTable.Rows(0).Item(ColumnName)) <> 0 Then
                        strParam &= IIf(strParam = "", "", " ;") _
                            & Replace(ColumnName.Substring(2), "_", " ") & ":- " & Format(Val(DataTable.Rows(0).Item(ColumnName)), "0.###")
                    End If
                Else
                    If Trim(DataTable.Rows(0).Item(ColumnName)) <> "" Then
                        strParam &= IIf(strParam = "", "", " ;") & Replace(ColumnName, "_", " ") & ":- " & Trim(DataTable.Rows(0).Item(ColumnName))
                    End If
                End If
            End If
            i = i + 1

        End While
        BuildCommentContextString = Trim(strParam)
    End Function
    Public Function SaveCommentForEmail(ByVal strCommentRowID As String, ByVal strComments As String, ByVal strByOn As String, ByVal strContextString As String, ByVal strFile As String) As String

        Dim strSubject, strAttachment, strSql, strMailRowID As String
        Dim MailObj As New BuyerEaseBH.SendingMails(CommonFxn)
        Dim dtEmail As DataTable

        strSubject = strContextString & IIf(strContextString <> "" And Trim(strByOn) <> "", ": ", "") & strByOn
        strAttachment = IIf(strFile <> "", "Output\Comment\" & strFile, "")
        dtEmail = GetCommentAttnEmails(strCommentRowID)

        ' --Insert EmailLog--------------------------------------------------
        strMailRowID = MailObj.DraftMail(strSubject, Trim(Replace(Replace(Replace(Replace(strComments, "'", "''"), "&lt;", "<"), "&gt;", ">"), " ;", "<br/>")), strAttachment, dtEmail)
        If strMailRowID = "" Then Return strMailRowID
        ' -------------------------------------------------------------------

        ' --Update Comment---------------------------------------------------
        strSql = "Update Comment Set EmailLogRowID = '" & Trim(strMailRowID) & "' " & _
            " Where pRowID='" & Trim(strCommentRowID) & "' "
        If CommonFxn.ExecuteQuery(strSql) < 0 Then Return ""
        ' -------------------------------------------------------------------
        Return strMailRowID
    End Function
    Public Function GetCommentAttn(ByVal strCommentID As String) As String
        Dim intLoop As Integer
        Dim strSql, strValue As String
        Dim tDs As DataSet = Nothing

        ' --- Get Data------------------------------------------------
        strSql = " Select t.UserName From (Select Um.UserName " & _
            " From CommentAttention CmtA Inner Join UserMaster um on CmtA.UserId = um.puserID " & _
            " Where CmtA.CommentID = '" & Trim(strCommentID) & "' " & _
            " UNION " & _
            " Select AC.DisplayName +' ['+a.DisplayName+']' As UserName " & _
            " From CommentAttention CmtA Inner Join Assocontact AC on CmtA.AssoContactID = Ac.pRowid " & _
            " Inner Join AssoHeader a on AC.AssoID = a.pRowID " & _
            " WHERE CmtA.CommentID = '" & Trim(strCommentID) & "' ) t Group by t.UserName " & _
            " Order by t.UserName "
        tDs = CommonFxn.GetData(strSql)
        ' ------------------------------------------------------------

        ' --- Build String -------------------------------------------
        strValue = ""
        For intLoop = 0 To tDs.Tables(0).Rows.Count - 1
            strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(tDs.Tables(0).Rows(intLoop).Item("UserName"))
        Next
        ' ------------------------------------------------------------

        Return strValue
    End Function
    Public Function GetCommentAttnEmails(ByVal strCommentID As String) As DataTable
        Dim strSql As String
        Dim tDs As DataSet

        ' --- Get Data------------------------------------------------
        strSql = " Select 300 + Convert(int,ah.AssociateTypeID) as EmailType, ISNULL(ac.pRowID,'') as EmailTypeID, " & _
            " ISNULL(ac.DisplayName,'') +' - '+ ISNULL(ah.DisplayName,'') +' ('+ sys.SubDescr +', '+ sysA.SubDescr +')'  as DisplayName, " & _
            " ISNULL(ac.Email,'') As EmailAddress, Convert(int,ah.AssociateTypeID) As AssoType, 3 As DetailType " & _
            " From CommentAttention ca " & _
            " Inner Join AssoContact ac on ac.pRowID = ca.AssoContactID " & _
            " Inner Join AssoHeader ah on ah.pRowID = ac.AssoID " & _
            " Inner join sysData22 sys On sys.GenID = '31' And sys.SubID = ah.AssociateTypeID " & _
            " Inner join sysData22 sysA On sysA.GenID = '34' And sysA.MainID = ah.AssociateTypeID And sysA.SubID = ac.ContType " & _
            " Where ca.CommentID = '" & Trim(strCommentID) & "' And ac.Email <> '' " & _
            "               UNION                   " & _
            " Select 0 as EmailType, ISNULL(um.pUserID,'') as EmailTypeID, " & _
            " um.UserName as DisplayName, um.Email As EmailAddress, 0 As AssoType, 0 As DetailType " & _
            " From CommentAttention ca " & _
            " Inner Join userMaster um on um.pUserID = ca.UserID " & _
            " Where ca.CommentID = '" & Trim(strCommentID) & "' And um.Email <> '' " & _
            " Order by AssoType Asc, DetailType Desc"

        tDs = CommonFxn.GetData(strSql)
        ' ------------------------------------------------------------

        Return tDs.Tables(0)
    End Function
    Public Function MarkCommentRead(ByVal strCommentID As String) As Boolean
        Dim strLogRowID As String

        strLogRowID = CommonFxn.GenerateNewID("CommentLog")
        strQry = "Insert into CommentLog (pRowID, LocID, CommentHdrID, recUser) " & _
            " Values( '" & strLogRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
            " '" & strCommentID & "', '" & CommonFxn.User.ID & "')"
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        Return True
    End Function
#End Region

#Region " Copy Enclosures "
    Public Function CopyEnclosures(ByVal strContextType As String, ByVal strContextID As String, ByVal strNewContextID As String, Optional ByVal IsCopyFile As Boolean = False) As Boolean
        Dim i As Integer
        Dim strNewRowID, strFileName As String
        Dim ds As DataSet
        Dim FileDetails As System.IO.FileInfo

        ' -------- Load Enclosures ----------------------------------------
        strQry = "  Select pRowID, IsMandatory, EnclType, ImageName, ImageExtn, Title, " & _
            " FileName, FileDate, Approve, ApproveDate, IsNull(ApprovedBy,'') As ApprovedBy, recUser, ISNULL(ImagePathID,'') As ImagePathID " & _
            " From Enclosures where ContextType = '" & strContextType & "' And ContextID = '" & strContextID & "' "
        ds = CommonFxn.GetData(strQry)
        '------------------------------------------------------------------
        ' -------- Insert Enclosures --------------------------------------
        For i = 0 To ds.Tables(0).Rows.Count - 1
            strNewRowID = CommonFxn.GenerateNewID("Enclosures")
            strQry = " Insert Into Enclosures ( pRowID, LocID, ContextType, ContextID, " & _
                " IsMandatory, EnclType, ImageName, ImageExtn, Title, FileName, FileDate, " & _
                " Approve, ApproveDate, ApprovedBy, recUser, ImagePathID ) " & _
                " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strContextType & "', '" & strNewContextID & "', " & ds.Tables(0).Rows(i).Item("IsMandatory") & ", " & _
                " '" & Trim(ds.Tables(0).Rows(i).Item("EnclType")) & "', " & _
                " '" & Replace(Trim(ds.Tables(0).Rows(i).Item("ImageName")), "'", "''") & "', " & _
                " '" & Replace(Trim(ds.Tables(0).Rows(i).Item("ImageExtn")), "'", "''") & "', " & _
                " '" & Replace(Trim(ds.Tables(0).Rows(i).Item("Title")), "'", "''") & "', " & _
                " '" & Replace(Trim(ds.Tables(0).Rows(i).Item("FileName")), "'", "''") & "', " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(i).Item("FileDate"), 1), 1) & ", " & _
                " " & ds.Tables(0).Rows(i).Item("Approve") & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(i).Item("ApproveDate"), 1), 1) & ", " & _
                " " & IIf(Trim(ds.Tables(0).Rows(i).Item("ApprovedBy")) = "", "Null", "'" & Trim(ds.Tables(0).Rows(i).Item("ApprovedBy")) & "'") & ", " & _
                " '" & CommonFxn.User.ID & "', " & _
                " " & IIf(Trim(CommonFxn.AlternateFilePathToken) = "", "NULL", "'" & Trim(CommonFxn.AlternateFilePathToken) & "'") & _
                " ) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                Return False
            End If

            If IsCopyFile Then
                Try
                    'strFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "Enclousers\" & Trim(ds.Tables(0).Rows(i).Item("pRowId")) & "." & Replace(Trim(ds.Tables(0).Rows(i).Item("ImageExtn")), "'", "''")
                    strFileName = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(ds.Tables(0).Rows(i).Item("ImagePathID"))) & "Enclousers\" & Trim(ds.Tables(0).Rows(i).Item("pRowId")) & "." & Replace(Trim(ds.Tables(0).Rows(i).Item("ImageExtn")), "'", "''")
                    FileDetails = New System.IO.FileInfo(strFileName)
                    If (FileDetails.Exists) Then
                        'strFileName = Replace(strFileName, Trim(ds.Tables(0).Rows(i).Item("pRowId")), Trim(strNewRowID))
                        strFileName = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(CommonFxn.AlternateFilePathToken)) & "Enclousers\" & Trim(strNewRowID) & "." & Replace(Trim(ds.Tables(0).Rows(i).Item("ImageExtn")), "'", "''")
                        FileDetails.CopyTo(strFileName)
                    End If
                Catch ex As Exception
                    Return False
                End Try
            End If
        Next
        '------------------------------------------------------------------
        Return True
    End Function
    Public Function DeleteEnclosures(ByVal strContextType As String, ByVal strContextID As String, Optional ByVal strEnclRowID As String = "") As Boolean
        ' -- Delete Enclosures -----------------------------------------------
        strQry = "Delete Enclosures " & _
            " Where ContextType = '" & strContextType & "' " & _
            " And ContextID = '" & strContextID & "' " & _
            " " & IIf(Trim(strEnclRowID) <> "", " And pRowID = '" & strEnclRowID & "' ", "") & " "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' --------------------------------------------------------------------
        Return True
    End Function
#End Region

#Region " Delete UDPs "
    Public Function DeleteUDPs(ByVal strContextType As String, ByVal strContextID As String, Optional ByVal strCommentRowID As String = "") As Boolean
        Dim strWhere As String

        strWhere = " ContextType = '" & strContextType & "' " & _
            " And ContextID = '" & strContextID & "' " & _
            " " & IIf(Trim(strCommentRowID) <> "", " And pRowID = '" & strCommentRowID & "' ", "") & " "

        ' -- Delete UDPs ----------------------------------------------
        strQry = "Delete UDPs " & _
            " Where 1=1 And " & strWhere & " "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' --------------------------------------------------------------------

        Return True
    End Function
#End Region

#Region " Delete Sample Request "
    Public Function RemoveSR(ByVal strSRID As String) As Boolean
        Dim intCanDelete As Int16
        intCanDelete = 0
        CommonFxn.ExecuteQuery("Begin Tran")

        'Delete To be Check for SelfRefID

        ' -- Update Sample Header For Image and Rate------------------------------------------
        If intCanDelete >= 0 Then
            strQry = " Update SampleRqstHdr set SRRateRowID = NULL, SRImageRowID = NULL, " & _
                  " SelfRefID = NULL " & _
                  " Where pRowID =  '" & strSRID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- Critical Analysis ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From SampleRqstCritical Where SRID = '" & strSRID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- T n A ------------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not CheckSRTnA(strSRID), -1, 0)
        End If
        If intCanDelete >= 0 Then
            strQry = "Delete From SmplTnA where SRID = '" & strSRID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Colors -----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From SampleRqstColor where SRID = '" & strSRID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Components -------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From SampleComponent where SRID = '" & strSRID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Images -----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From SampleRqstImage where SRID = '" & strSRID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Tech Specs -------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From SampleRqstTechSpecs where SRID = '" & strSRID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Price Quote ------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From SampleRqstRate where SRID = '" & strSRID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Product Specification --------------------------------------
        If intCanDelete >= 0 Then
            strQry = " DELETE From SampleRqstProdSpecs WHERE SRID = '" & strSRID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- T n A ------------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not CheckSRTnA(strSRID), -1, 0)
        End If
        If intCanDelete >= 0 Then
            strQry = "Delete From SmplTnA where SRID = '" & strSRID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Comments ---------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteComment("61", strSRID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Enclosures -------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteEnclosures("61", strSRID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Sample Cost Sheet ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM SampleCostsheetColorSizeDetails WHERE SRID = '" & strSRID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        If intCanDelete >= 0 Then
            strQry = "DELETE FROM SampleCostSheet WHERE SRID = '" & strSRID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Selling Price Dtl ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM SampleSellingPrice WHERE SRID = '" & strSRID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Sample Request Header --------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete from  SampleRqstHdr where pRowID = '" & strSRID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return False
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return True
        End If
    End Function
    Private Function CheckSRTnA(ByVal strSRID As String) As Boolean
        strQry = " Select pRowID From SmplTnA sTnA " & _
            " Where sTnA.SRID = '" & strSRID & "' " & _
            "       And (sTnA.ActualDt is not null " & _
            "           Or sTnA.pRowID in (Select c.ContextID from Comment c " & _
            "                       where c.ContextType='62' and c.ContextID = sTnA.pRowID) ) "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count > 0 Then Return False
        Return True
    End Function
#End Region

#Region " Compliance Support Function "
    Public Function IsVendorCompliant(ByVal strCustomerID As String, ByVal strVendorID As String) As Boolean
        strQry = " SELECT dbo.GetVendorCompliant('" & strCustomerID & "','" & strVendorID & "') As Result "
        ds = CommonFxn.GetData(strQry)
        If IsNothing(ds) OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then Return False
        Return (Val(ds.Tables(0).Rows(0).Item("Result")) > 0)
    End Function
    Public Function IsVendorCompliantV1(ByVal strCustomerID As String, ByVal strVendorID As String) As Boolean
        Dim strView As String
        strView = GetComplianceView(strVendorID)
        strQry = " Select Count(*) From (" & strView & ") tbl " & _
            " Where tbl.Pass = 'F' And tbl.CustomerID = '" & strCustomerID & "' "
        ds = CommonFxn.GetData(strQry)
        Return ds.Tables(0).Rows(0).Item(0) = 0
    End Function
    Public Function GetComplianceView(Optional ByVal strVendorID As String = "") As String
        Dim strView As String
        strView = " Select aComp.AssoID As CustomerID, aComp.pRowID As CustomerComplianceRowID, " & _
            " aComp.ComplianceRowID  As ComplianceID, mComp.Descr As ComplianceDescr, ISNULL(cGrade.pRowID,'') As ComplianceGradeID, " & _
            " ISNULL(cGrade.CriteriaDescr,'') As GradeDescr, ISNULL(cGrade.Color,'white') As GradeColor, " & _
            " ISNULL(cGrade.SignDescr,'<') As SignDescr, ISNULL(cGrade.Marks,100) As MarksRequired, " & _
            " ISNULL(vComp.VendorID,'') As VendorID, ISNULL(vComp.pRowID,'') As VendorComplianceRowID, " & _
            " ISNULL(vComp.ComplianceCriteriaID,'') As VendorGradeID, ISNULL(vComp.MarksObtained,0) As MarksObtained, " & _
            " Pass = Case ISNULL(cGrade.SignDescr,'<') " & _
            " 	    When '>=' Then (Case When ISNULL(vComp.MarksObtained,0) >= ISNULL(cGrade.Marks,100) Then 'P' Else 'F' End) " & _
            " 	    Else (Case When ISNULL(vComp.pRowID,'') <> '' Then 'P' Else 'F' End) " & _
            "             End, vComp.ReauditDate As  ReauditDate " & _
            " From AssoCustomerCompliance aComp " & _
            " Inner Join ComplianceHeader mComp on mComp.pRowID = aComp.ComplianceRowID " & _
            " Left Join ComplianceCriteria cGrade on cGrade.pRowID = aComp.ComplianceRateID " & _
            " Left Join AssoComplianceHeader vComp on vComp.ComplianceID = aComp.ComplianceRowID " & _
            "       " & IIf(Trim(strVendorID) = "", "", " And vComp.VendorID = '" & strVendorID & "' ") & " " & _
            " 	    And vComp.pRowID in (Select Top 1 c1.pRowID From AssoComplianceHeader c1 " & _
            " 	                            Where c1.VendorID = vComp.VendorID And c1.ComplianceID = vComp.ComplianceID And c1.Status=1 " & _
            " 	                            Order by c1.AuditDate Desc) "
        Return strView
    End Function
#End Region

#Region " Quality Report Support Function "
    Public Function GetQRTeamMode(ByVal strQRHdrAlias As String, ByVal strUserID As String) As String
        Dim strView As String
        strView = "[dbo].[GetQRTeamModeX] (" & strQRHdrAlias & ".QRID," & strQRHdrAlias & ".pRowID,'" & strUserID & "')"
        Return strView

        strView = " Select Min(Case trx.UserType When '05' Then '00' Else trx.UserType End) " & _
            " From (Select Min(tbl.UserType) As UserType From QRPOItemDtl " & _
            "	        Inner Join POItemDtl on POItemDtl.pRowID = QRPOItemDtl.POItemDtlRowID " & _
            "	        Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            "	        Inner Join (Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '01' And UT.SubTeamID = PO.MRTeam And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '02' And UT.SubTeamID = PO.LRID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '03' And UT.SubTeamID = PO.QRID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '04' And UT.SubTeamID = PO.QPAID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '00' And UT.SubTeamID = PO.TeamID And UT.UserID = '" & strUserID & "') tbl " & _
            "               On (tbl.pRowID is null or (tbl.pRowID is not null And tbl.pRowID = POItemHdr.POID) ) " & _
            "	        Where QRPOItemDtl.QRHdrID = " & strQRHdrAlias & ".pRowID " & _
            "                   UNION              " & _
            "       Select '00' From UserTeams Where UserType = '03' And SubTeamID = " & strQRHdrAlias & ".QRID And UserID = '" & strUserID & "' " & _
            "                   UNION              " & _
            "	    Select '00' From UserTeams Where UserType = '05' And UserID = '" & strUserID & "') trx "
        Return strView
    End Function

    Public Function GetQRSampleSizeAndDefects(ByVal strInspLvlID As String, ByVal dblBatchSize As Double, ByVal strQLMajorID As String, ByVal strQLMinorID As String) As String
        Dim strQry, strReturnValue As String
        Dim intCriticalAllowed As Integer
        Dim ds As DataSet

        ' -- Get Sample Size Descr & Qty -----------------------------
        strQry = " Select Top 1 tbl.SampleCode as SampleSizeID, tbl.BatchSize, gd.MainDescr as SampleSizeDescr, gd.numVal1 As SampleSizeQty " & _
            " From (" & _
            "       Select Top 1 SampleCode, BatchSize " & _
            "           From (Select Top 1 SampleCode, BatchSize From InspLvlDtl " & _
            "                   Where InspHdrID = '" & strInspLvlID & "' And SignDescr = '<=' " & _
            "                   And BatchSize >= " & dblBatchSize & " " & _
            "                   Order by BatchSize Asc) v " & _
            "                       Union                       " & _
            "       Select Top 1 SampleCode, BatchSize From InspLvlDtl " & _
            "       Where InspHdrID = '" & strInspLvlID & "' And SignDescr = '>' " & _
            "       Order by BatchSize Asc) tbl " & _
            " Inner Join GenMst gd on gd.GenID = '320' and gd.pGenRowID = tbl.SampleCode " & _
            " Order by BatchSize Asc "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return "&nbsp;|0|0|0"

        strReturnValue = ds.Tables(0).Rows(0).Item("SampleSizeDescr") _
            & "|" & ds.Tables(0).Rows(0).Item("SampleSizeID") _
            & "|" & Format(ds.Tables(0).Rows(0).Item("SampleSizeQty"), "0")
        ' ------------------------------------------------------------

        ' -- Get Major & Minor Defects Allowed -----------------------
        strQry = " Select Accepted from QualityLevelDtl " & _
            " Where QLHdrID = '" & strQLMajorID & "' " & _
            "           And SampleCode = '" & ds.Tables(0).Rows(0).Item("SampleSizeID") & "' "
        strQry &= "          " & Chr(253) & "            " & _
            " Select Accepted from QualityLevelDtl " & _
            " Where QLHdrID = '" & strQLMinorID & "' " & _
            "           And SampleCode = '" & ds.Tables(0).Rows(0).Item("SampleSizeID") & "' "
        ds = CommonFxn.GetData(strQry)

        ' QL (Major)
        strReturnValue &= "|"
        If ds.Tables(0).Rows.Count > 0 Then
            strReturnValue &= Format(ds.Tables(0).Rows(0).Item("Accepted"), "0")
        End If

        ' QL (Minor)
        strReturnValue &= "|"
        If ds.Tables(1).Rows.Count > 0 Then
            strReturnValue &= Format(ds.Tables(1).Rows(0).Item("Accepted"), "0")
        End If

        ' Get Critical Defects Allowed From Company Master
        intCriticalAllowed = FrontObject.RetrieveInfo("CompanyMaster", "1=1", " ISNULL(CriticalAllowed,0) ", True)
        strReturnValue &= "|" & Format(intCriticalAllowed, "0")
        ' ------------------------------------------------------------
        Return strReturnValue
    End Function

    Public Function AddQRItemDetails(ByVal strQRHdrID As String, ByVal strPOItemIDs As String, ByVal strCustomerID As String, ByVal strVendorID As String, ByVal intInspectionMode As Integer, Optional ByVal intProductPicture As Integer = 0) As Boolean
        Dim intLoop, k As Integer
        Dim strPOItemID, strInspectionResultID, arrPOItemIds(), arrIDs() As String
        Dim colQualityDefect As Collection

        If Trim(strPOItemIDs) = "" Then Return True
        arrPOItemIds = strPOItemIDs.Split("|")
        If IsNothing(arrPOItemIds) Then Return True


        ' Load Default Inspection Result
        strInspectionResultID = FrontObject.RetrieveInfo("GenMst", "GenID='530' And numVal2=1", "ISNULL(Min(pGenRowID),'')")

        For intLoop = 0 To arrPOItemIds.Length - 1
            If Trim(arrPOItemIds(intLoop)) = "" Then Continue For
            arrIDs = Split(Trim(arrPOItemIds(intLoop)), Chr(29))
            strPOItemID = Trim(arrIDs(0))
            If Trim(strPOItemID) = "" Then Continue For

            If Not CheckPOAssociates(Trim(strPOItemID), strCustomerID, strVendorID) Then Return False
            colQualityDefect = GetQLDefectHdrs(Trim(strPOItemID), strCustomerID, strVendorID)
            If Trim(colQualityDefect.Item("ItemID")) = "" Then Continue For

            If intInspectionMode < 4 Then
                If Not AddQRPOItemDetails(strQRHdrID, Trim(strPOItemID), colQualityDefect, "", strInspectionResultID, intInspectionMode, intProductPicture) Then Return False
            ElseIf arrIDs.Length > 1 Then
                For k = 1 To arrIDs.Length - 1
                    If Trim(arrIDs(k)) = "" Then Continue For
                    If Not AddQRPOItemDetails(strQRHdrID, Trim(strPOItemID), colQualityDefect, Trim(arrIDs(k)), strInspectionResultID, intInspectionMode, intProductPicture) Then Return False
                Next
            End If
        Next
        Return True
    End Function

    Public Function AddQRPOItemDetails(ByVal sQRHdrID As String, ByVal sPOItemDtlRowID As String, ByVal colQualityDefect As Collection, ByVal sBaseMaterialKey As String, _
                                ByVal sInspectionResultID As String, ByVal iInspectionMode As Integer, ByVal iProductPicture As Integer) As Boolean
        Dim sQRPOItemHdrID, strNewID, strDefultImage, sBaseMaterialID, sBaseMaterialAddOnInfo, arrBaseMaterial() As String

        ' -- Get Material Details ----------------------------------------
        sQRPOItemHdrID = "" : sBaseMaterialID = "" : sBaseMaterialAddOnInfo = ""
        If Trim(sBaseMaterialKey) <> "" Then
            arrBaseMaterial = Split(sBaseMaterialKey, Chr(27))
            If arrBaseMaterial.Length > 0 Then sBaseMaterialID = Trim(arrBaseMaterial(0))
            If arrBaseMaterial.Length > 1 Then sBaseMaterialAddOnInfo = Trim(arrBaseMaterial(1))
        End If
        ' ----------------------------------------------------------------

        ' -- INSERT INTO QRPOItemHdr Table -------------------------------
        If iInspectionMode > 1 Then
            strQry = " SELECT TOP 1 pRowID FROM QRPOItemHdr " & _
                 "  WHERE QRHdrID = '" & sQRHdrID & "' "
            If iInspectionMode < 4 Then
                strQry &= " AND ItemID = '" & Trim(colQualityDefect.Item("ItemID")) & "' "
            Else
                strQry &= " AND BaseMaterialID = '" & Trim(sBaseMaterialID) & "' "
                ' " AND ISNULL(BaseMaterial_AddOnInfo, '') = '" & Replace(Trim(sBaseMaterialAddOnInfo), "'", "''") & "' "
            End If

            If InStr("__2__4__", "_" & iInspectionMode & "_") > 0 Then strQry &= " AND ISNULL(ColorID,'') = '" & Trim(colQualityDefect.Item("ColorID")) & "' "
            ds = CommonFxn.GetData(strQry)
            If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                sQRPOItemHdrID = Trim(ds.Tables(0).Rows(0).Item("pRowID"))
            End If
        End If

        If iInspectionMode < 2 OrElse Trim(sQRPOItemHdrID) = "" Then
            sQRPOItemHdrID = CommonFxn.GenerateNewID("QRPOItemHdr")
            strQry = " INSERT INTO QRPOItemHdr(pRowID, LocID, QRHdrID, ItemID, BaseMaterialID, BaseMaterial_AddOnInfo, ColorID,  " & _
                "  PKG_App_InspectionResultID, PKG_App_Pallet_InspectionResultID, PKG_App_Master_InspectionResultID, PKG_App_Inner_InspectionResultID, PKG_App_Unit_InspectionResultID, PKG_App_ShippingMark_InspectionResultID, " & _
                "  PKG_Me_InspectionResultID, PKG_Me_Pallet_InspectionResultID, PKG_Me_Master_InspectionResultID, PKG_Me_Inner_InspectionResultID, PKG_Me_Unit_InspectionResultID, " & _
                "  Barcode_InspectionResultID, Barcode_Pallet_InspectionResultID, Barcode_Master_InspectionResultID, Barcode_Inner_InspectionResultID, Barcode_Unit_InspectionResultID, " & _
                "  OnSiteTest_InspectionResultID, WorkmanShip_InspectionResultID, ItemMeasurement_InspectionResultID, FabricInspection_InspectionResultID, ProductSpecification_InspectionResultID, Overall_InspectionResultID, " & _
                "  recAddDt, recDt, recDirty, recEnable, recUser) " & _
                " Values ( '" & sQRPOItemHdrID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & sQRHdrID & "', " & _
                " " & IIf(iInspectionMode < 4 AndAlso Trim(colQualityDefect.Item("ItemID")) <> "", "'" & Trim(colQualityDefect.Item("ItemID")) & "'", "Null") & ", " & _
                " " & IIf(iInspectionMode > 3 AndAlso Trim(sBaseMaterialID) <> "", "'" & Trim(sBaseMaterialID) & "'", "Null") & ", " & _
                " " & IIf(iInspectionMode > 3 AndAlso Trim(sBaseMaterialAddOnInfo) <> "", "'" & Replace(Trim(sBaseMaterialAddOnInfo), "'", "''") & "'", "Null") & ", " & _
                " " & IIf(InStr("__2__4__", "_" & iInspectionMode & "_") > 0 AndAlso Trim(colQualityDefect.Item("ColorID")) <> "", "'" & Trim(colQualityDefect.Item("ColorID")) & "'", "Null") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionResultID) = "", "Null", "'" & Trim(sInspectionResultID) & "'") & ", " & _
                "  getDate(), getDate(), 1, 1, '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            ' Insert Image From Product
            If (iProductPicture > 0) Then
                strDefultImage = AddImageToQRItemDetails(sQRHdrID, sQRPOItemHdrID, sPOItemDtlRowID)
                If Trim(strDefultImage) <> "" Then
                    strQry = " Update QRPOItemHdr SET " & _
                         " DefaultImageRowID = '" & Trim(strDefultImage) & "' " & _
                         " WHERE pRowID = '" & Trim(sQRPOItemHdrID) & "' AND DefaultImageRowID IS NULL "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            End If
        End If
        If Trim(sQRPOItemHdrID) = "" Then Return True
        ' ----------------------------------------------------------------

        ' -- INSERT INTO QRPOItemDtl Table -------------------------------
        strNewID = CommonFxn.GenerateNewID("QRPOItemDtl")
        strQry = " INSERT INTO QRPOItemDtl (pRowID, LocID, POItemDtlRowID, QRHdrID, QRPOItemHdrID, BaseMaterialID, BaseMaterial_AddOnInfo," & _
            " QualityDefectHdrID, SampleRqstHdrlRowID, recAddUser, recAddDt, recDirty, recEnable, recUser) " & _
            " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
            " '" & Trim(sPOItemDtlRowID) & "', '" & Trim(sQRHdrID) & "', '" & Trim(sQRPOItemHdrID) & "', " & _
            " " & IIf(iInspectionMode > 3 AndAlso Trim(sBaseMaterialID) <> "", "'" & Trim(sBaseMaterialID) & "'", "Null") & ", " & _
            " " & IIf(iInspectionMode > 3 AndAlso Trim(sBaseMaterialAddOnInfo) <> "", "'" & Replace(Trim(sBaseMaterialAddOnInfo), "'", "''") & "'", "Null") & ", " & _
            " " & IIf(Trim(colQualityDefect.Item("QDRowID")) <> "", "'" & Trim(colQualityDefect.Item("QDRowID")) & "'", "Null") & ", " & _
            " " & IIf(Trim(colQualityDefect.Item("SRRowID")) <> "", "'" & Trim(colQualityDefect.Item("SRRowID")) & "'", "Null") & ", " & _
            " '" & CommonFxn.User.ID & "', getDate(), 1, 1, '" & CommonFxn.User.ID & "')"
        If CommonFxn.ExecuteQuery(strQry, strNewID, "Insertion", "QRPOItemDtl") < 0 Then Return False
        ' ----------------------------------------------------------------

        Return True
    End Function

    Public Function AddImageToQRItemDetails(ByVal sQRHdrID As String, ByVal sQRPOItemHdrID As String, ByVal sPODtlId As String) As String
        Dim sQry, sImageRowID, strSourceFileName, strFileExt, strSourcePath, strDestFullPath, arr() As String
        Dim i As Integer
        If Trim(sQRHdrID) = "" OrElse Trim(sQRPOItemHdrID) = "" OrElse Trim(sPODtlId) = "" Then Return ""

        sImageRowID = "" : strSourceFileName = "" : strFileExt = "" : strSourcePath = "" : strDestFullPath = ""

        ' -- Get Image Details -----------------------------------------------
        ' -- Change By Virendra Singh 19-03-2015 for JnJ, For Add Image in Inspection from Item Master and Sample Both
        sQry = "select smpl.ImageName, smpl.ImageExtn,'Sample' as Title   from SampleRqstImage smpl INNER JOIN POItemHdr on POItemHdr.SRID=smpl.SRID " & _
             " and POItemHdr.pRowID in (select POItemHdrID from POItemDtl where POItemDtl.pRowID ='" & Trim(sPODtlId) & "') where smpl.ImageName is not null and smpl.ImageName!='' "
        ds = CommonFxn.GetData(sQry)

        If ds.Tables(0).Rows.Count < 1 Then
            sQry = "SELECT ItemMst.ImageName, ItemMst.ImageExtn,'Product' as Title  " & _
                " FROM ItemMst " & _
                " INNER JOIN POItemDtl on POItemDtl.ItemID = ItemMst.pRowID " & _
                " WHERE ItemMst.ImageName is not null and ItemMst.ImageName!='' and POItemDtl.pRowID = '" & Trim(sPODtlId) & "' "
            ds = CommonFxn.GetData(sQry)
        End If

        If ds.Tables(0).Rows.Count < 1 Then Return ""
        For i = 0 To ds.Tables(0).Rows.Count - 1
            strSourceFileName = Trim(ds.Tables(0).Rows(i).Item("ImageName"))
            If Trim(strSourceFileName) = "" Then Return ""
            arr = Split(strSourceFileName, ".")
            strFileExt = Trim(arr(UBound(arr)))

            ' -- Insert Digital Record -------------------------------------------
            sImageRowID = CommonFxn.GenerateNewID("QRPOItemDtl_Image")
            sQry = "INSERT INTO QRPOItemDtl_Image (pRowID, LocID, QRHdrID, QRPOItemHdrID, " & _
                    "       Title, ImageName, ImageExtn, recEnable, recAddDt, recDt, recUser, ImagePathID) " & _
                    "   VALUES ('" & sImageRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    "       '" & Trim(sQRHdrID) & "', '" & Trim(sQRPOItemHdrID) & "', " & _
                    "       '" & Trim(ds.Tables(0).Rows(i).Item("Title")) & "', '" & sImageRowID & "." & strFileExt & "', '" & Replace(Trim(strFileExt), "'", "''") & "', " & _
                    "       1, getDate(),getdate(),'" & CommonFxn.User.ID & "'," & IIf(Trim(CommonFxn.AlternateFilePathToken) = "", "NULL", "'" & Trim(CommonFxn.AlternateFilePathToken) & "'") & ")"
            If CommonFxn.ExecuteQuery(sQry) < 0 Then Return ""
            ' --------------------------------------------------------------------

            ' -- Copy Image ------------------------------------------------------
            Try
                If Trim(ds.Tables(0).Rows(i).Item("Title")) = "Product" Then
                    strSourcePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "Images\" & strSourceFileName
                Else
                    strSourcePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "SRImage\" & strSourceFileName
                End If
                'strDestFullPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\" & sImageRowID & "." & strFileExt

                ' following line is added in place of previous commented line to support alternate path of Output and community folder, 
                ' Added by Mohit on 24 Jun 2015 for Indian Inc
                strDestFullPath = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot, Trim(CommonFxn.AlternateFilePathToken)) & "QRImages\" & sImageRowID & "." & strFileExt
                System.IO.File.Copy(strSourcePath, strDestFullPath, True)
            Catch ex As Exception
                Return ""
            End Try
        Next
        ' --------------------------------------------------------------------
        Return sImageRowID
    End Function

    Public Function CheckPOAssociates(ByVal PODtlID As String, ByVal CustID As String, ByVal VendorID As String) As Boolean
        Dim strQry As String
        Dim ds As DataSet

        strQry = " Select Count(*) " & _
          " From POItemDtl " & _
          " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
          " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
          "                         And POHdr.CustomerID = '" & CustID & "' " & _
          "                         And POHdr.VendorID = '" & VendorID & "' " & _
          " Where POItemDtl.pRowID = '" & PODtlID & "' "
        ds = CommonFxn.GetData(strQry)
        Return ds.Tables(0).Rows.Count > 0
    End Function

#Region " Quality Report - Sending Mails "
    Public Function QualityReport_SendIntimationViaMail(ByVal drQRHdr As DataRow, ByVal dtItemHdr As DataTable, ByVal dtEmail As DataTable, _
            ByVal iVendorAcceptance As Integer, ByVal iReportFormat As Integer, ByVal sAcceptanceComments As String, _
            Optional ByVal bAcceptanceIntimation As Boolean = False, Optional ByVal bHtmlLinkEnable As Boolean = False, Optional ByVal UseQRAsSenderName As Boolean = False, Optional ByVal blnSendEmailType As Boolean = False) As String

        If IsNothing(drQRHdr) OrElse IsNothing(dtItemHdr) OrElse dtItemHdr.Rows.Count < 1 Then Return "51~576" 'Return caption id for - 'Incorrect Parameters'
        Dim sValue, sValue2, sEmailID, sSubject, sBody, sAttachment, sEmailWithReport, sEmailOnlyBody, sPath, sPathWebGlobal, sAttachEncloser, sMailRptName, sSenderName, sEmailforcombindMail As String
        Dim drEmail() As DataRow = Nothing
        Dim dtEnclose As DataTable
        Dim blnSentLink, blnSentAttachment, blnSentHtmlLink, blnSentCombindMail As Boolean
        Dim intLoop As Integer
        blnSentCombindMail = blnSendEmailType
        ' -- Fetch Email IDs -----------------------------------------------
        If IsNothing(dtEmail) OrElse dtEmail.Rows.Count < 1 Then
            strQry = " SELECT pRowID, ISNULL(ID,'') As ID, ISNULL(Name,'') AS Name, EmailID, recType, IsLink, IsReport, IsHtmlLink, 1 As IsSelected " & _
                " FROM QRPOIntimationDetails " & _
                " WHERE QRHdrID = '" & Trim(drQRHdr.Item("pRowID")) & "' And IsRcvApplicable > 0" & _
                "           " & Chr(253) & "         " & _
                " SELECT pRowID, ImageName " & _
                " FROM Enclosures WHERE ContextType = '71'  " & _
                "   AND numval1 > 0 AND ContextID = '" & Trim(drQRHdr.Item("pRowID")) & "' "
            ds = CommonFxn.GetData(strQry)
            If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 Then dtEmail = ds.Tables(0)
        End If

        If Not IsNothing(dtEmail) Then
            If (blnSentCombindMail) Then
                drEmail = dtEmail.Select("IsSelected = 1", "")
            Else
                drEmail = dtEmail.Select("IsSelected = 1", "IsLink")
            End If
        End If

        If IsNothing(drEmail) OrElse drEmail.Length < 1 Then Return "51~573" 'Return caption id for - 'Count Not Get Email IDs.'
        ' -------------------------------------------------------------------

        sSubject = "" : sBody = "" : sAttachment = "" : sEmailWithReport = "" : sEmailOnlyBody = "" : sAttachEncloser = "" : sEmailforcombindMail = ""

        ' -- Build Enclosures ----------------------------------------------
        strQry = " SELECT pRowID, ImageName, Title, ISNULL(ImagePathID,'') As ImagePathID " & _
            " FROM Enclosures WHERE ContextType = '71'  " & _
            "   AND numval1 > 0 AND ContextID = '" & Trim(drQRHdr.Item("pRowID")) & "' "
        ds = CommonFxn.GetData(strQry)
        dtEnclose = ds.Tables(0)

        For intLoop = 0 To dtEnclose.Rows.Count - 1
            If Trim(dtEnclose.Rows(intLoop).Item("ImageName")) = "" Then Continue For
            'sAttachEncloser &= IIf(Trim(sAttachEncloser) <> "", Chr(253), "") & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "/Output/Enclousers/" & Trim(dtEnclose.Rows(intLoop).Item("ImageName"))
            sAttachEncloser &= IIf(Trim(sAttachEncloser) <> "", Chr(253), "") & CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(dtEnclose.Rows(intLoop).Item("ImagePathID"))) & "Enclousers/" & Trim(dtEnclose.Rows(intLoop).Item("ImageName"))
            'If Trim(dtEnclose.Rows(intLoop).Item("Title")) <> "" Then sAttachEncloser &= IIf(Trim(sAttachEncloser) <> "", Chr(7), "") & Trim(dtEnclose.Rows(intLoop).Item("Title"))
            sAttachEncloser &= IIf(Trim(sAttachEncloser) <> "", Chr(7), "") & Trim(dtEnclose.Rows(intLoop).Item("ImageName"))
        Next
        ' -------------------------------------------------------------------


        ' -- Initialization Default Variables ------------------------------
        sPathWebGlobal = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebGlobal)
        blnSentLink = Not bAcceptanceIntimation AndAlso Trim(sPathWebGlobal) <> "" AndAlso iVendorAcceptance > 5
        blnSentAttachment = Not bAcceptanceIntimation
        blnSentHtmlLink = bAcceptanceIntimation AndAlso Trim(sPathWebGlobal) <> "" AndAlso iVendorAcceptance > 5 AndAlso bHtmlLinkEnable
        ' -------------------------------------------------------------------

        ' -- Build Subject --------------------------------------------------
        sSubject = GetMailSubject(drQRHdr, DictionaryCaption.LanguageType.BaseLanguage, bAcceptanceIntimation)
        sValue2 = GetMailSubject(drQRHdr, DictionaryCaption.LanguageType.SecondLanguage, bAcceptanceIntimation)
        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~74")) > 0 Then
            sSubject = "RE: " & sSubject & IIf(Trim(sSubject) <> Trim(sValue2), "   " & Trim(sValue2), "")
        Else
            sSubject = "{" & Trim(CommonFxn.SystemValues.Item("ProductName")) & "} RE: " & sSubject & IIf(Trim(sSubject) <> Trim(sValue2), "   " & Trim(sValue2), "")
        End If

        ' -------------------------------------------------------------------

        ' -- Build Mail body ------------------------------------------------
        sBody = GetMailBody(drQRHdr, dtItemHdr, bAcceptanceIntimation, sAcceptanceComments, blnSentLink, blnSentHtmlLink, DictionaryCaption.LanguageType.BaseLanguage)
        sValue2 = GetMailBody(drQRHdr, dtItemHdr, bAcceptanceIntimation, sAcceptanceComments, blnSentLink, blnSentHtmlLink, DictionaryCaption.LanguageType.SecondLanguage)
        sBody &= IIf(Trim(sBody) <> Trim(sValue2), "<br/><br/>" & Replace(Trim(sValue2), "###LINK###", "###SLINK###"), "")
        ' -------------------------------------------------------------------

        ' -- Build Attachment -----------------------------------------------
        If blnSentAttachment Then sAttachment = DisplayQualityReportAttachment(Trim(drQRHdr.Item("pRowID")), iReportFormat)
        ' -------------------------------------------------------------------
        'Email Log Report Name Start
        sMailRptName = ""
        If blnSentAttachment Then
            Dim strAttachString(), strTemp() As String
            strAttachString = Split(sAttachment, Chr(253))
            For i = 0 To strAttachString.Length - 1
                strTemp = Split(strAttachString(i), Chr(7))
                If Trim(strTemp(0)) <> "" Then
                    If strTemp.Length > 1 Then
                        sMailRptName = strTemp(1)
                    ElseIf strTemp.Length > 0 Then
                        sMailRptName = ""
                    End If
                End If
            Next
        End If
        'Email Log Report Name End

        ' -- Set Sender Name -----
        sSenderName = IIf(UseQRAsSenderName, IIf(Trim(drQRHdr.Item("Inspector")) = "", Trim(drQRHdr.Item("QR")), Trim(drQRHdr.Item("Inspector"))), IIf(Not CommonFxn.User.LoggedIn AndAlso bAcceptanceIntimation, Trim(drQRHdr.Item("Vendor")), CommonFxn.User.Name))
        ' ------------------------

        ' -- Send Mail's ----------------------------------------------------
        Dim MailObj As New BuyerEaseBH.SendingMails(CommonFxn)
        For intLoop = 0 To drEmail.Length - 1
            sEmailID = Trim(drEmail(intLoop).Item("EmailID"))
            If sEmailID = "" Then Continue For
            If (blnSentCombindMail AndAlso Not bAcceptanceIntimation) Then
                sEmailforcombindMail &= IIf(Trim(sEmailforcombindMail) <> "", ",", "") & sEmailID
            Else

                If (blnSentLink AndAlso Val(drEmail(intLoop).Item("IsLink")) > 0) OrElse (blnSentHtmlLink AndAlso Val(drEmail(intLoop).Item("IsHtmlLink")) > 0) Then
                    sValue = "" : sValue2 = "" : sPath = ""

                    sPath = Trim(drQRHdr.Item("pRowID")) & "|" & sEmailID
                    sPath = CommonFxn.EncrypStr(sPath)
                    sPath = sPathWebGlobal & IIf(blnSentLink AndAlso Val(drEmail(intLoop).Item("IsLink")) > 0, "QRInspectionReview.aspx", "QR/InspectionReportEntryViaHTML.aspx") & "?OptionID=301021000&Session=" & sPath
                    '============== Set Link in Msg Body ==========================
                    sValue = "" : sValue2 = ""
                    sValue2 = "<p style='font-size: 12px'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~595") _
                        & " <a style='color: red; font-weight: bold' href='" & sPath & "'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~594") & "</a>" _
                        & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~596") & "</p>"
                    sValue = Replace(sBody, "###LINK###", sValue2)

                    If InStr(sValue, "###SLINK###") > 0 Then
                        sValue2 = "<p style='font-size: 12px'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~595") _
                            & " <a style='color: red; font-weight: bold' href='" & sPath & "'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~594") & "</a>" _
                            & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~596") & "</p>"
                        sValue = Replace(sValue, "###SLINK###", sValue2)
                    End If
                    '==============================================================
                    sValue2 = ""
                    If blnSentAttachment AndAlso Val(drEmail(intLoop).Item("IsReport")) > 0 Then sValue2 = sAttachment
                    If Trim(sAttachEncloser) <> "" Then sValue2 &= IIf(Trim(sValue2) <> "", Chr(253), "") & sAttachEncloser
                    If Not MailObj.SendMail("", sSenderName, sEmailID, sSubject, sValue, sValue2, True, False) Then
                        'Email Log---10June2015(DK)
                        FrontObject.EmailSendingLog(0, "QRINSINT", "Inspection Mail Intimation", sEmailID, sSubject, "", "", "", "", Trim(drQRHdr.Item("pRowID")), "", IIf(blnSentAttachment, 1, 0), IIf(blnSentAttachment, sMailRptName, 0), "")
                        Return CommonFxn.ErrObj.ErrorMessage
                    End If
                    'Email Log---10June2015(DK)
                    FrontObject.EmailSendingLog(1, "QRINSINT", "Inspection Mail Intimation", sEmailID, sSubject, "", "", "", "", Trim(drQRHdr.Item("pRowID")), "", IIf(blnSentAttachment, 1, 0), IIf(blnSentAttachment, sMailRptName, 0), "")
                ElseIf blnSentAttachment AndAlso Val(drEmail(intLoop).Item("IsReport")) > 0 Then
                    sEmailWithReport &= IIf(Trim(sEmailWithReport) <> "", ",", "") & sEmailID
                Else
                    sEmailOnlyBody &= IIf(Trim(sEmailOnlyBody) <> "", ",", "") & sEmailID
                End If
            End If
        Next

        If bAcceptanceIntimation Then
            sEmailID = Trim(drQRHdr.Item("InspectorEmail"))
            If Trim(sEmailID) <> "" AndAlso InStr("__" & sEmailID & "__", Trim(sEmailOnlyBody)) < 0 Then
                sEmailOnlyBody &= IIf(Trim(sEmailOnlyBody) <> "", ",", "") & sEmailID
            End If

            sEmailID = Trim(drQRHdr.Item("QREmail"))
            If Trim(sEmailID) <> "" AndAlso InStr("__" & sEmailID & "__", Trim(sEmailOnlyBody)) < 0 Then
                sEmailOnlyBody &= IIf(Trim(sEmailOnlyBody) <> "", ",", "") & sEmailID
            End If
        End If
        If (Not blnSentCombindMail) Then
            sBody = Replace(sBody, "###LINK###", "")
            sBody = Replace(sBody, "###SLINK###", "")
        End If
        If Trim(sEmailWithReport) <> "" Then
            If Trim(sAttachEncloser) <> "" Then sAttachment &= IIf(Trim(sAttachment) <> "", Chr(253), "") & sAttachEncloser
            If Not MailObj.SendMail("", sSenderName, sEmailWithReport, sSubject, sBody, sAttachment, True, False) Then
                'Email Log---10June2015(DK)
                FrontObject.EmailSendingLog(0, "QRINSINT", "Inspection Mail Intimation", sEmailWithReport, sSubject, "", "", "", "", Trim(drQRHdr.Item("pRowID")), "", IIf(blnSentAttachment, 1, 0), IIf(blnSentAttachment, sMailRptName, 0), "")
                Return CommonFxn.ErrObj.ErrorMessage
            End If
            'Email Log---10June2015(DK)
            FrontObject.EmailSendingLog(1, "QRINSINT", "Inspection Mail Intimation", sEmailWithReport, sSubject, "", "", "", "", Trim(drQRHdr.Item("pRowID")), "", IIf(blnSentAttachment, 1, 0), IIf(blnSentAttachment, sMailRptName, 0), "")
        End If

        If Trim(sEmailOnlyBody) <> "" Then
            'Remove senderName in case of VendorAcceptance
            If Not MailObj.SendMail("", "", sEmailOnlyBody, sSubject, sBody, sAttachEncloser, True, False) Then
                'Email Log---10June2015(DK)
                FrontObject.EmailSendingLog(0, "QRINSINT", "Inspection Mail Intimation", sEmailOnlyBody, sSubject, "", "", "", "", Trim(drQRHdr.Item("pRowID")), "", 0, "", "")
                Return CommonFxn.ErrObj.ErrorMessage
            End If
            'Email Log---10June2015(DK)
            FrontObject.EmailSendingLog(1, "QRINSINT", "Inspection Mail Intimation", sEmailOnlyBody, sSubject, "", "", "", "", Trim(drQRHdr.Item("pRowID")), "", 0, "", "")
        End If
        If Trim(sEmailforcombindMail) <> "" AndAlso blnSentCombindMail Then
            sValue = "" : sValue2 = "" : sPath = ""

            sPath = Trim(drQRHdr.Item("pRowID")) & "|" & Trim(drEmail(0).Item("EmailID"))
            sPath = CommonFxn.EncrypStr(sPath)
            sPath = sPathWebGlobal & IIf(blnSentLink AndAlso Val(drEmail(0).Item("IsLink")) > 0, "QRInspectionReview.aspx", "QR/InspectionReportEntryViaHTML.aspx") & "?OptionID=301021000&Session=" & sPath
            '============== Set Link in Msg Body ==========================
            sValue = "" : sValue2 = ""
            sValue2 = "<p style='font-size: 12px'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~595") _
                & " <a style='color: red; font-weight: bold' href='" & sPath & "'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~594") & "</a>" _
                & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~596") & "</p>"
            sValue = Replace(sBody, "###LINK###", sValue2)

            If InStr(sValue, "###SLINK###") > 0 Then
                sValue2 = "<p style='font-size: 12px'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~595") _
                    & " <a style='color: red; font-weight: bold' href='" & sPath & "'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~594") & "</a>" _
                    & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~596") & "</p>"
                sValue = Replace(sValue, "###SLINK###", sValue2)
            End If
            '==============================================================
            sValue2 = ""
            If blnSentAttachment And Val(drEmail(0).Item("IsReport")) > 0 Then sValue2 = sAttachment
            If Trim(sAttachEncloser) <> "" Then sAttachment &= IIf(Trim(sAttachment) <> "", Chr(253), "") & sAttachEncloser
            If Not MailObj.SendMail("", sSenderName, sEmailforcombindMail, sSubject, sValue, sValue2, True, False) Then
                FrontObject.EmailSendingLog(0, "QRINSINT", "Inspection Mail Intimation", sEmailWithReport, sSubject, "", "", "", "", Trim(drQRHdr.Item("pRowID")), "", IIf(blnSentAttachment, 1, 0), IIf(blnSentAttachment, sMailRptName, 0), "")
                Return CommonFxn.ErrObj.ErrorMessage
            End If
            FrontObject.EmailSendingLog(1, "QRINSINT", "Inspection Mail Intimation", sEmailforcombindMail, sSubject, "", "", "", "", Trim(drQRHdr.Item("pRowID")), "", IIf(blnSentAttachment, 1, 0), IIf(blnSentAttachment, sMailRptName, 0), "")
        End If
        ' -------------------------------------------------------------------
        Return ""
    End Function

    Private Function GetMailSubject(ByVal drQRHdr As DataRow, ByVal langType As DictionaryCaption.LanguageType, Optional ByVal bAcceptanceIntimation As Boolean = False) As String
        Dim sValue = "", sValue2, sSubject As String
        sValue2 = FrontObject.removeZeros(drQRHdr.Item("pRowID"), 3)
        If Trim(sValue2) <> "" Then sValue &= IIf(Trim(sValue) = "", "", ", ") & DicCapFxn.GetDictionaryCaption(langType, "51~574") & " - " & sValue2 'No.'
        sValue2 = Trim(drQRHdr.Item("CustomerAbbrv"))
        If Trim(sValue2) <> "" Then sValue &= IIf(Trim(sValue) = "", "", ", ") & DicCapFxn.GetDictionaryCaption(langType, "00~30") & " - " & sValue2 ' Customer
        ' Jnitin PO number in subject by Anoop 
        If drQRHdr.Table.Columns.Contains("PONumber") Then
            sValue2 = Trim(drQRHdr.Item("PONumber"))
            If Trim(sValue2) <> "" Then sValue &= IIf(Trim(sValue) = "", "", ", ") & DicCapFxn.GetDictionaryCaption(langType, "51~525") & " - " & sValue2 'PO No.'
        End If
        sValue2 = Trim(drQRHdr.Item("VendorAbbrv"))
        If Trim(sValue2) <> "" Then sValue &= IIf(Trim(sValue) = "", "", ", ") & DicCapFxn.GetDictionaryCaption(langType, "00~35") & " - " & sValue2 'Vendor

        sSubject = Trim(drQRHdr.Item("ActivityAbbrv")) & DicCapFxn.GetDictionaryCaption(langType, "51~327") _
            & " (" & sValue & ") " & Trim(drQRHdr.Item("StatusDescr")) _
            & " - " & DicCapFxn.GetDictionaryCaption(langType, "51~" & IIf(bAcceptanceIntimation, "577", "578")) ' Okayed by Vendor, Please Review
        Return sSubject
    End Function

    Private Function GetMailBody(ByVal drQRHdr As DataRow, ByVal dtItemHdr As DataTable, ByVal bAcceptanceIntimation As Boolean, ByVal sAcceptanceComments As String, ByVal blnSentLink As Boolean, _
                                ByVal blnSentHtmlLink As Boolean, ByVal langType As DictionaryCaption.LanguageType) As String

        Dim sBody, sValue2 As String
        Dim iVal As Integer

        If bAcceptanceIntimation Then
            iVal = Val(CommonFxn.Company.Company.Item("MaxIntimationExpireDuration"))
        Else : iVal = Val(CommonFxn.Company.Company.Item("IntimationExpireDuration"))
        End If

        sBody = "<p style='font-size: 12px'>" & DicCapFxn.GetDictionaryCaption(langType, "51~579") _
            & "<span style='font-weight: bold'>" & FrontObject.removeZeros(drQRHdr.Item("pRowID"), 3) & "</span>" _
            & " " & DicCapFxn.GetDictionaryCaption(langType, "51~580") & " <span style='font-weight: bold'>" & CommonFxn.DateCheck.DateToString(drQRHdr.Item("InspectionDt")) & "</span>."
        If Not bAcceptanceIntimation Then
            sBody &= DicCapFxn.GetDictionaryCaption(langType, "51~581") & "&nbsp;<span style='color: red; font-weight: bold'>" & Trim(drQRHdr.Item("StatusDescr")) & "</span>."
            If iVal > 0 Then
                sBody &= "<br /><b>" & DicCapFxn.GetDictionaryCaption(langType, "51~582") & " <span style='color: red'>" & iVal & " " & DicCapFxn.GetDictionaryCaption(langType, "51~584") & "</span>.</b>"
            End If
        Else
            sBody &= ", " & DicCapFxn.GetDictionaryCaption(langType, "51~583") & " <span style='font-weight: bold'>" & Trim(drQRHdr.Item("StatusDescr")) & "</span>" _
                & " " & DicCapFxn.GetDictionaryCaption(langType, "51~585") & " <span style='color: red; font-weight: bold'>" & _
                IIf(Trim(sAcceptanceComments) = "", "", DicCapFxn.GetDictionaryCaption(langType, "51~586")) & _
                DicCapFxn.GetDictionaryCaption(langType, "51~587") & "</span>."
            sValue2 = Trim(drQRHdr.Item("VendorAppectanceByUser"))
            If Trim(sValue2) <> "" Then
                sBody &= " " & DicCapFxn.GetDictionaryCaption(langType, "51~589") & " " & Trim(sValue2) & " " & DicCapFxn.GetDictionaryCaption(langType, "51~588")
            Else
                sValue2 = Trim(drQRHdr.Item("VendorAppectanceByName"))
                If Trim(sValue2) = "" Then sValue2 = Trim(drQRHdr.Item("VendorAppectanceByEmail"))
                sBody &= " " & DicCapFxn.GetDictionaryCaption(langType, "51~590") & " (" & Trim(sValue2) & ")"
            End If
            sBody &= "  " & DicCapFxn.GetDictionaryCaption(langType, "51~568") & " " & Format(Val(drQRHdr.Item("VendorAcceptanceIntimationHours")), "##0") & " " & DicCapFxn.GetDictionaryCaption(langType, "51~591")
        End If
        sBody &= "<br />" & DicCapFxn.GetDictionaryCaption(langType, "51~592") & "<br /></p>"
        ' -------------------------------------------------------------------

        ' -- Put Header -----------------------------------------------------
        sBody &= DisplayQualityReportHeader(drQRHdr, False, langType)
        ' -------------------------------------------------------------------

        ' -- Put PO & Item Details ------------------------------------------
        sBody &= DisplayQualityReportItemDetails(dtItemHdr, Val(drQRHdr.Item("InspectionMode")), False, langType)
        ' -------------------------------------------------------------------

        ' -- Link to Accept -------------------------------------------------
        If blnSentLink OrElse blnSentHtmlLink Then sBody &= "###LINK###" ' Acceptance Required; Intimate with Report Only
        ' -------------------------------------------------------------------

        ' -- Comment --------------------------------------------------------
        If Trim(sAcceptanceComments) <> "" Then
            sBody &= "<br><p style='font-size: 12px;'><b>" & DicCapFxn.GetDictionaryCaption(langType, "51~593") & "</b><br/>&nbsp;&nbsp;" & Trim(sAcceptanceComments) & "&nbsp;</p>"
        End If
        Return sBody
    End Function

    Public Function DisplayQualityReportHeader(ByVal drHdr As DataRow, ByVal bCss As Boolean, Optional ByVal langType As DictionaryCaption.LanguageType = DictionaryCaption.LanguageType.English) As String
        If IsNothing(drHdr) Then Return ""
        Dim sHTML, sClass As String

        sHTML = ""
        ' -------- Gap -------------------------------------------------
        sClass = IIf(Not bCss, "style='color:#333333; font-size:11px;'", "class='questext2'")
        sHTML &= "<table cellpadding='1' cellspacing='0' width='100%' border='0' " & sClass & ">"
        ' --------------------------------------------------------------

        ' -------- Customer, Vemdor, Inspection Mo. --------------------
        sHTML &= "<tr height='24'>"

        '' Customer
        sClass = IIf(Not bCss, "style='border-left: silver thin solid; border-right: #e2e2e2 1px solid; border-top: silver thin solid;'", "class='BorderLeftSilver BorderRight BorderTopSilver'")
        sHTML &= "<td nowrap width='2%' align='left' valign='top' " & sClass & ">&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "00~" & IIf(Val(drHdr.Item("POType")) > 50, "31", "30")) & "&nbsp;</td>" ' Company, Customer
        sClass = IIf(Not bCss, "style='border-right: #e2e2e2 1px solid; border-top: silver thin solid; font-weight: bold'", "class='BorderRight BorderTopSilver Bold'")
        sHTML &= "<td width='38%' align='left' valign='top' " & sClass & ">"
        sHTML &= "" & IIf(Val(drHdr.Item("POType")) > 50, Trim(drHdr.Item("CompanyName")), Trim(drHdr.Item("Customer"))) & "&nbsp;</td>"

        '' Vendor
        sClass = IIf(Not bCss, "style='border-left: silver thin solid; border-right: #e2e2e2 1px solid; border-top: silver thin solid'", "class='BorderLeftSilver BorderRight BorderTopSilver'")
        sHTML &= "<td nowrap width='2%' align='left' valign='top' " & sClass & ">&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "00~" & IIf(Val(drHdr.Item("POType")) > 20 And Val(drHdr.Item("POType")) < 30, "31", "35")) & "&nbsp;</td>" ' Company, Vendor
        sClass = IIf(Not bCss, "style='border-right: #e2e2e2 1px solid; border-top: silver thin solid; font-weight: bold'", "class='BorderRight BorderTopSilver Bold'")
        sHTML &= "<td width='28%' align='left' valign='top' " & sClass & ">"
        sHTML &= "" & IIf(Val(drHdr.Item("POType")) > 20 And Val(drHdr.Item("POType")) < 30, Trim(drHdr.Item("CompanyName")), Trim(drHdr.Item("Vendor"))) & "&nbsp;</td>"

        '' Inspection No.
        sClass = IIf(Not bCss, "style='border-left: silver thin solid; border-right: #e2e2e2 1px solid; border-top: silver thin solid'", "class='BorderLeftSilver BorderRight BorderTopSilver'")
        sHTML &= "<td nowrap width='2%' align='left' valign='top' " & sClass & ">&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "51~574") & "&nbsp;</td>" ' No.
        sClass = IIf(Not bCss, "style='border-right:silver thin solid; border-top: silver thin solid; font-weight: bold'", "class='BorderRight BorderTopSilver Bold'")
        sHTML &= "<td nowrap width='28%' align='left' valign='top' " & sClass & ">"
        sHTML &= "" & FrontObject.removeZeros(drHdr.Item("pRowID"), 3) & "&nbsp;</td>"

        sHTML &= "</tr>"
        ' --------------------------------------------------------------

        ' -------- Inspector, Factory, Inspection Date -----------------
        sHTML &= "<tr height='24'>"
        '' Inspector
        sClass = IIf(Not bCss, "style='border-left: silver thin solid; border-right: #e2e2e2 1px solid; border-top: silver thin solid;'", "class='BorderLeftSilver BorderRight BorderTopSilver'")
        sHTML &= "<td nowrap width='2%' align='left' valign='top' " & sClass & ">&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "51~533") & "&nbsp;</td>" 'Inspector 
        sClass = IIf(Not bCss, "style='border-right: #e2e2e2 1px solid; border-top: silver thin solid; font-weight: bold'", "class='BorderRight BorderTopSilver Bold'")
        sHTML &= "<td width='38%' align='left' valign='top' " & sClass & ">"
        sHTML &= "" & Trim(drHdr.Item("Inspector")) & "&nbsp;</td>"

        '' Factory
        sClass = IIf(Not bCss, "style='border-left: silver thin solid; border-right: #e2e2e2 1px solid; border-top: silver thin solid'", "class='BorderLeftSilver BorderRight BorderTopSilver'")
        sHTML &= "<td nowrap width='2%' align='left' valign='top' " & sClass & ">&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "51~575") & "&nbsp;</td>" ' Address
        sClass = IIf(Not bCss, "style='border-right: #e2e2e2 1px solid; border-top: silver thin solid; font-weight: bold'", "class='BorderRight BorderTopSilver Bold'")
        sHTML &= "<td width='28%' align='left' valign='top' " & sClass & ">"
        sHTML &= "" & Trim(drHdr.Item("VendorAddress")) & "&nbsp;</td>"

        '' Inspection Date
        sClass = IIf(Not bCss, "style='border-left: silver thin solid; border-right: #e2e2e2 1px solid; border-top: silver thin solid'", "class='BorderLeftSilver BorderRight BorderTopSilver'")
        sHTML &= "<td nowrap width='2%' align='left' valign='top' " & sClass & ">&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "00~32") & "&nbsp;</td>" ' Date
        sClass = IIf(Not bCss, "style='border-right:silver thin solid; border-top: silver thin solid; font-weight: bold'", "class='BorderRight BorderTopSilver Bold'")
        sHTML &= "<td nowrap width='28%' align='left' valign='top' " & sClass & ">"
        sHTML &= "" & CommonFxn.DateCheck.DateToString(drHdr.Item("InspectionDt")) & "&nbsp;</td>"

        sHTML &= "</tr>"
        ' --------------------------------------------------------------

        ' -------- Activity, Status ------------------------------------
        sHTML &= "<tr height='24'>"

        '' Activity
        sClass = IIf(Not bCss, "style='background-color:#e2e2e2; border-left: silver thin solid; border-right: #e2e2e2 1px solid; border-top: silver thin solid; font-size: 14px; font-weight: bold'", "class='silver BorderLeftSilver BorderRight BorderTopSilver questext2Big Bold'")
        sHTML &= "<td nowrap width='40%' colspan='2' align='left' valign='top' " & sClass & ">"
        sHTML &= "&nbsp;" & Trim(drHdr.Item("Activity")) & "&nbsp;</td>"

        '' Status
        sClass = IIf(Not bCss, "style='background-color:#e2e2e2;border-left: silver thin solid; border-right: silver thin solid; border-top: silver thin solid; font-size: 14px; font-weight: bold'", "class='silver BorderLeftSilver BorderRightSilver BorderTopSilver questext2Big Bold'")
        sHTML &= "<td nowrap width='60%' colspan='4' align='center' valign='top' " & sClass & ">"
        sHTML &= "&nbsp;" & Trim(drHdr.Item("StatusDescr")) & "&nbsp;</td>"

        sHTML &= "</tr>"
        ' -------- Send Mail Type ------------------------------------
        sClass = "style='background-color:#e2e2e2;border-left: silver thin solid; border-right: silver thin solid; border-top: silver thin solid; font-size: 11px; font-weight: bold'"
        sHTML &= "<tr height='20'>"
        sHTML &= "<td nowrap width='40%' colspan='6' align='Center' valign='top' " & sClass & ">"
        sHTML &= "&nbsp; Send Combind Mail- &nbsp;"
        sHTML &= "<input type='checkbox' id='chkSendMailType' runat='server' name='chkSendMailType' onclick='SetSendMailType()' >"
        sHTML &= "<input type='hidden' id='hdSendMailType' name='hdSendMailType' value=''>"
        sHTML &= "</td></tr>"
        ' --------------------------------------------------------------
        sHTML &= "</table>"
        Return sHTML
    End Function
    Public Function DisplayQualityReportItemDetails(ByVal dtItemHdr As DataTable, ByVal intInspectionMode As Integer, ByVal bCss As Boolean, _
                                                    Optional ByVal langType As DictionaryCaption.LanguageType = DictionaryCaption.LanguageType.English) As String

        If IsNothing(dtItemHdr) OrElse dtItemHdr.Rows.Count < 1 Then Return ""

        Dim intLoop, intLoop0, intLoop1 As Integer
        Dim sHTML, sClass, strValue, strValue2, strQRPOItemHdrID, strPONo, strLastPONo, strItem, strLastItem, strItemDs, strLastItemDs, strColor, strLastColor, strBaseMatID, strLastBaseMatID As String

        strPONo = "" : strLastPONo = "" : strValue = "" : strValue2 = ""
        sHTML = "" : intLoop = 0 : intLoop0 = 0 : intLoop1 = 0

        sHTML = ""
        ' -------- Gap -------------------------------------------------
        sClass = "style='color:#333333; font-size:11px; font-weight: bold'"
        sHTML &= "<table cellpadding='2' cellspacing='0' width='100%' border='0' " & sClass & " >"
        ' --------------------------------------------------------------

        ' -------- Column Heading --------------------------------------
        sHTML &= "<tr height='24'>"
        sClass = "style='background-color:#e2e2e2; border-left: silver thin solid; border-right: silver thin solid; border-top: silver thin solid;'"
        sHTML &= "<td align='center' valign='middle' nowrap " & sClass & " >&nbsp;</td>"

        sClass = "style='background-color:#e2e2e2; border-right: silver thin solid; border-top: silver thin solid;'"
        If intInspectionMode > 3 Then sHTML &= "<td align='center' valign='middle' nowrap " & sClass & " >&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "51~110") & "&nbsp;</td>" 'Material

        sClass = "style='background-color:#e2e2e2; border-right: silver thin solid; border-top: silver thin solid;'"
        If intInspectionMode < 2 Then sHTML &= "<td align='center' valign='middle' nowrap " & sClass & " >&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "51~525") & "&nbsp;</td>" 'Po No.

        sHTML &= "<td colspan='2' align='center' valign='middle' nowrap " & sClass & " >&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(langType, "00~151"), " ", "&nbsp;<br/>&nbsp;") & "&nbsp;</td>" ' Item Reference
        If intInspectionMode > 1 Then sHTML &= "<td align='center' valign='middle' nowrap " & sClass & ">&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "51~525") & "&nbsp;</td>"

        sHTML &= "<td nowrap align='center' valign='middle' " & sClass & " >&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "51~" & IIf(intInspectionMode < 4, "120", "121")) & "&nbsp;</td>" ' Order, Required
        sHTML &= "<td nowrap align='center' valign='middle' " & sClass & " >&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "51~122") & "&nbsp;</td>" 'Available

        sClass = "style='background-color:#e2e2e2; border-right: silver thin solid; border-top: silver thin solid;'"
        sHTML &= "<td nowrap align='center' valign='middle' " & sClass & " >&nbsp;" & DicCapFxn.GetDictionaryCaption(langType, "51~123") & "&nbsp;</td>" 'Accepted
        sHTML &= "</tr>"
        ' --------------------------------------------------------------

        ' ================ PO Details ============================================================
        While intLoop < dtItemHdr.Rows.Count
            strQRPOItemHdrID = Trim(dtItemHdr.Rows(intLoop).Item("QRPOItemHdrID"))
            intLoop1 = 0 : strItem = "" : strLastItem = "" : strItemDs = "" : strLastItemDs = "" : strColor = "" : strLastColor = "" : strBaseMatID = "" : strLastBaseMatID = ""

            Do While intLoop < dtItemHdr.Rows.Count AndAlso Trim(dtItemHdr.Rows(intLoop).Item("QRPOItemHdrID")) = Trim(strQRPOItemHdrID)

                ' PO No.
                If Trim(dtItemHdr.Rows(intLoop).Item("PONO")) = "" Then
                    strPONo = Trim(dtItemHdr.Rows(intLoop).Item("IIPONo"))
                Else
                    strPONo = Mid(Trim(dtItemHdr.Rows(intLoop).Item("PONO")), 1, 30)
                    If Len(Trim(dtItemHdr.Rows(intLoop).Item("PONO"))) > 30 Then strPONo &= "..."
                End If

                ' Item Ref
                strItem = IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")))
                If Trim(strItem) = "" Then
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItem = Trim(dtItemHdr.Rows(intLoop).Item("ItemNo"))
                    Else
                        strItem = FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)
                    End If
                End If



                sHTML &= "<tr>"
                sClass = "style='background-color:#FFFFE0; border-left: silver thin solid; border-right: #e2e2e2 1px solid; border-top: #e2e2e2 1px solid;'"
                sHTML &= "<td width='1%' align='right' valign='middle' " & sClass & ">" & (intLoop + 1) & ".</td>"


                strColor = Trim(dtItemHdr.Rows(intLoop).Item("ColorID"))
                If intInspectionMode > 3 Then
                    strValue = ""
                    strBaseMatID = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterialID"))
                    If strLastBaseMatID <> strBaseMatID Then
                        strValue = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterialDs"))
                        If Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo")) <> "" Then strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo"))
                        If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                    ElseIf intInspectionMode = 5 AndAlso strLastColor <> strColor AndAlso Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then
                        If Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo")) <> "" AndAlso Trim(strLastItem) <> Trim(strItem) Then strValue = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo"))
                        strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                    ElseIf Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo")) <> "" AndAlso Trim(strLastItem) <> Trim(strItem) Then
                        strValue = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo"))
                    End If
                    sClass = "style='background-color:#FFFFE0; border-right: #e2e2e2 1px solid; " & IIf(strLastBaseMatID <> strBaseMatID, "border-top: #e2e2e2 1px solid;", "") & "'"
                    sHTML &= "<td align='left' valign='middle' " & sClass & ">" & strValue & "&nbsp;</td>"
                End If

                ' PO No.
                If intInspectionMode < 2 Then
                    sClass = "style='background-color:#FFFFE0; border-right: #e2e2e2 1px solid; " & IIf(strLastPONo <> strPONo, "border-top: #e2e2e2 1px solid;", "") & "'"
                    sHTML &= "<td align='left' valign='middle' " & sClass & ">" & IIf(strLastPONo <> strPONo, strPONo, "") & "&nbsp;</td>"
                End If

                ' Item Reference
                strValue = ""
                If strLastItem <> strItem Then
                    strValue2 = IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")))
                    strValue = strValue2
                    If Trim(strValue2) <> "" Then strValue &= " ("
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strValue &= Trim(dtItemHdr.Rows(intLoop).Item("ItemNo"))
                    Else
                        strValue &= FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)
                    End If
                    If Trim(strValue2) <> "" Then strValue &= ")"
                    If Trim(dtItemHdr.Rows(intLoop).Item("ItemBriefDescr")) <> "" Then strValue &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("ItemBriefDescr"))

                    If intInspectionMode < 4 AndAlso Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr")) <> "" Then strValue &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr"))
                    If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strValue &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                    If Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")) = "" And Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr")) <> "" Then
                        strValue &= ", " & Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr"))
                    End If
                ElseIf intInspectionMode = 3 And Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then
                    strValue = Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                End If

                sClass = "style='background-color:#FFFFE0; border-right: #e2e2e2 1px solid; " & IIf(strLastItem <> strItem, "border-top: #e2e2e2 1px solid;", "") & "'"
                sHTML &= "<td align='left' valign='middle' " & sClass & ">" & strValue & "&nbsp;</td>"

                ' Item Description
                strItemDs = Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemDescr"))
                If Trim(strValue) = "" Then strItemDs = Trim(dtItemHdr.Rows(intLoop).Item("ItemDescr"))
                sClass = "style='background-color:#FFFFE0; border-right: #e2e2e2 1px solid; " & IIf(strLastItemDs <> strItemDs, "border-top: #e2e2e2 1px solid;", "") & "'"
                sHTML &= "<td align='left' valign='middle' " & sClass & ">" & IIf(strLastItemDs <> strItemDs, strItemDs, "") & "&nbsp;</td>"

                ' PO No.
                sClass = "style='background-color:#FFFFE0; border-right: #e2e2e2 1px solid; " & IIf(intLoop1 < 1 OrElse strLastPONo <> strPONo, "border-top: #e2e2e2 1px solid;", "") & "'"
                If intInspectionMode > 1 Then sHTML &= "<td align='left' valign='middle' " & sClass & ">" & IIf(intLoop1 < 1 OrElse strLastPONo <> strPONo, strPONo, "") & "&nbsp;</td>"

                ' Order Qty
                sClass = "style='background-color:#FFFFE0; border-right: #e2e2e2 1px solid; border-top: #e2e2e2 1px solid;'"
                sHTML &= "<td  align='right' valign='middle' " & sClass & " >" & Format(dtItemHdr.Rows(intLoop).Item("OrderQty"), "##,##0.####") & "</td>"

                ' Available Qty
                sClass = "style='border-right: #e2e2e2 1px solid; border-top: #e2e2e2 1px solid;'"
                sHTML &= "<td align='right' valign='middle' " & sClass & " >" & Format(dtItemHdr.Rows(intLoop).Item("AvailableQty"), "0.####") & "</td>"

                ' Accepted Qty
                sClass = "style='border-right: silver thin solid; border-top: #e2e2e2 1px solid;'"
                sHTML &= "<td align='right' valign='middle' " & sClass & " >" & Format(dtItemHdr.Rows(intLoop).Item("AcceptedQty"), "0.####") & "</td>"
                sHTML &= "</tr>"

                strLastPONo = strPONo : strLastItem = strItem : strLastItemDs = strItemDs : strLastColor = strColor : strLastBaseMatID = strBaseMatID
                intLoop += 1 : intLoop1 += 1
            Loop
            intLoop0 += 1
        End While
        ' ========================================================================================        

        ' -------- Gap -------------------------------------------------
        sClass = "style='border-top: silver thin solid; font-size: 4px;'"
        sHTML &= "<tr><td align='center' colspan='" & IIf(intInspectionMode < 4, 7, 8) & "' valign='middle' nowrap " & sClass & ">&nbsp;</td></tr>"
        ' --------------------------------------------------------------

        sHTML &= "</table>"

        Return sHTML
    End Function
    Private Function DisplayQualityReportAttachment(ByVal strQRHdrID As String, ByVal iReportFormat As String) As String
        Dim strPath, strParamInfo, strRptType As String
        Dim RepPDfView As PDFReportFunction

        strPath = "" : strRptType = "" : strParamInfo = ""
        ' -- Initalize Variables --------------------------------------------
        If iReportFormat < 5 Then
            strParamInfo = strQRHdrID
            strRptType = "INSP_REP_ENTRY_" & (iReportFormat + 1)
        ElseIf iReportFormat = 8 Then
            strParamInfo = strQRHdrID
            strRptType = "INSP_REP_ENTRY_" & (iReportFormat)
        Else
            Select Case iReportFormat
                Case Else
                    Return ""
            End Select

        End If
        ' -------------------------------------------------------------------

        ' -- Generate Report ------------------------------------------------
        Try
            RepPDfView = New PDFReportFunction(CommonFxn, Trim(strRptType), strParamInfo, "", 1, "")
            If Trim(RepPDfView.ReportName) <> "" Then
                strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "/Temp/" & RepPDfView.ReportName _
                    & Chr(7) & RepPDfView.ReportName
                '' & Chr(7) & "Inspection_Report_No_" & FrontObject.removeZeros(strQRHdrID, 3) & ".pdf"
            End If
        Catch ex As Exception
            strPath = ""
        End Try
        ' -------------------------------------------------------------------

        Return strPath
    End Function
#End Region

#Region " Get SampleSizecode and QL defects "
    Public Function GetQLDefectHdrs(ByVal PODtlId As String, ByVal CustID As String, ByVal VendorID As String) As Collection
        Dim strQry, strQDRowID, strSRRowID, strItemID, strColorID As String
        Dim ds As DataSet

        ' -- Load Quality Defects for the Product & Customer ----------------
        strQry = " Select pRowID as QlDefectHdrId from QualityDefectHdr " _
          & " Where recEnable = 1 And CustID = '" & CustID & "' " _
          & "   And ProdID = (Select prodId from Itemmst IM inner join POItemDtl PO on PO.ItemID = IM.pRowID  " _
          & " and PO.pRowId  = '" & PODtlId & "') "
        ' -- Load Quality Defects for the Product & Any Customer ------------
        strQry &= "             " & Chr(253) & "            " _
           & " Select pRowID as QlDefectHdrId from QualityDefectHdr " _
           & " Where recEnable = 1 And CustID is NULL " _
           & "      And ProdID = (Select ProdID from Itemmst IM inner join POItemDtl PO on PO.ItemID = IM.pRowID  " _
           & "                          And PO.pRowId  = '" & PODtlId & "') "
        ' -- Load Quality Defects for the Customer, Vendor, & ItemID --------
        strQry &= "             " & Chr(253) & "            " _
           & " Select ISNULL(max(SR.pRowId),'') as sampleRqstHdrID " _
           & " From SampleRqstHdr SR " _
           & " inner join POItemDtl PO on PO.ItemId = SR.ItemID " _
           & " where SR.CustomerID = '" & CustID & "'" _
           & " AND SR.VendorId = '" & VendorID & "'" _
           & " AND PO.pRowId = '" & PODtlId & "' " _
           & " AND SR.Status <='20' "
        ' -- Load ItemID & Color ID  ----------------------------------------
        strQry &= "             " & Chr(253) & "            " & _
            " SELECT ISNULL(ItemId,'') as ItemId, ISNULL(ColorID,'') as ColorID " & _
            " FROM POItemDtl " & _
            " WHERE pRowId  = '" & PODtlId & "' "
        ds = CommonFxn.GetData(strQry)

        strQDRowID = "" : strSRRowID = "" : strItemID = "" : strColorID = ""
        If ds.Tables(0).Rows.Count > 0 Then
            strQDRowID = Trim(ds.Tables(0).Rows(0).Item(0))
        ElseIf ds.Tables(1).Rows.Count > 0 Then
            strQDRowID = Trim(ds.Tables(1).Rows(0).Item(0))
        End If

        If ds.Tables(2).Rows.Count > 0 Then strSRRowID = ds.Tables(2).Rows(0).Item(0)

        If ds.Tables(3).Rows.Count > 0 Then
            strItemID = Trim(ds.Tables(3).Rows(0).Item("ItemId"))
            strColorID = Trim(ds.Tables(3).Rows(0).Item("ColorID"))
        End If

        Dim colTemp As New Collection
        colTemp.Add(strQDRowID, "QDRowID")
        colTemp.Add(strSRRowID, "SRRowID")
        colTemp.Add(strItemID, "ItemID")
        colTemp.Add(strColorID, "ColorID")
        Return colTemp
    End Function
#End Region

#Region " Delete Quality Report "
    Public Function RemoveQualityReport(ByVal strQRHdrID As String) As Boolean
        Dim intCanDelete As Int16
        intCanDelete = 0
        CommonFxn.ExecuteQuery("Begin Tran")

        ' -- Update PO TnA ----------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(ResetQRAllPOTnA(strQRHdrID), 0, -1)
        End If
        ' ---------------------------------------------------------------

        ' -- Update Default Digital Image -------------------------------
        If intCanDelete >= 0 Then
            strQry = " Update QRPOItemHdr Set DefaultImageRowID = NULL WHERE QRHdrID = '" & Trim(strQRHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        If intCanDelete >= 0 Then
            strQry = " Update QRPOItemDtl0 Set DefaultImageRowID = NULL WHERE QRHdrID = '" & Trim(strQRHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Audit Worksheet - Piece Wise -------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRAuditWorksheetDetails " & _
                " WHERE QRPOItemDtlRowID in (select pRowID from QRPOItemDtl where QRHdrID = '" & strQRHdrID & "' )"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Audit Worksheet - Batch Wise -------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRAuditBatchDetails " & _
                " WHERE QRPOItemHdrID in (Select QRPOItemHdr.pRowID FROM QRPOItemHdr " & _
                "                           WHERE QRPOItemHdr.pRowID = QRAuditBatchDetails.QRPOItemHdrID " & _
                "                               AND QRPOItemHdr.QRHdrID = '" & strQRHdrID & "' " & _
                "                         ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Packaging Appearance - Label Description -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_PKG_App_Details " & _
                " WHERE QRPOItemHdrID in (Select QRPOItemHdr.pRowID FROM QRPOItemHdr " & _
                "                           WHERE QRPOItemHdr.pRowID = QRPOItemDtl_PKG_App_Details.QRPOItemHdrID " & _
                "                               AND QRPOItemHdr.QRHdrID = '" & strQRHdrID & "' " & _
                "                         ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Sample Purpose ---------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_Sample_Purpose " & _
                " WHERE QRPOItemHdrID in (Select QRPOItemHdr.pRowID FROM QRPOItemHdr " & _
                "                           WHERE QRPOItemHdr.pRowID = QRPOItemDtl_Sample_Purpose.QRPOItemHdrID " & _
                "                               AND QRPOItemHdr.QRHdrID = '" & strQRHdrID & "' " & _
                "                         ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- On-site Test - Measurements --------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_OnSite_Test " & _
                " WHERE QRPOItemHdrID in (Select QRPOItemHdr.pRowID FROM QRPOItemHdr " & _
                "                           WHERE QRPOItemHdr.pRowID = QRPOItemDtl_OnSite_Test.QRPOItemHdrID " & _
                "                               AND QRPOItemHdr.QRHdrID = '" & strQRHdrID & "' " & _
                "                         ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Item Measurement -------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_ItemMeasurement " & _
                " WHERE QRPOItemHdrID in (Select QRPOItemHdr.pRowID FROM QRPOItemHdr " & _
                "                           WHERE QRPOItemHdr.pRowID = QRPOItemDtl_ItemMeasurement.QRPOItemHdrID " & _
                "                               AND QRPOItemHdr.QRHdrID = '" & strQRHdrID & "' " & _
                "                         ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Product Specification --------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_ProdSpecs " & _
                " WHERE QRPOItemHdrID in (Select QRPOItemHdr.pRowID FROM QRPOItemHdr " & _
                "                           WHERE QRPOItemHdr.pRowID = QRPOItemDtl_ProdSpecs.QRPOItemHdrID " & _
                "                               AND QRPOItemHdr.QRHdrID = '" & strQRHdrID & "' " & _
                "                         ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Material Inspection ----------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_MaterialInspectionDtl " & _
                " WHERE QRPOItemHdrID in (Select QRPOItemHdr.pRowID FROM QRPOItemHdr " & _
                "                           WHERE QRPOItemHdr.pRowID = QRPOItemDtl_MaterialInspectionDtl.QRPOItemHdrID " & _
                "                               AND QRPOItemHdr.QRHdrID = '" & strQRHdrID & "' " & _
                "                         ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- More Parameter ---------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemMoreParamDtl_Save " & _
                " WHERE QRPOItemHdrID in (Select QRPOItemHdr.pRowID FROM QRPOItemHdr " & _
                "                           WHERE QRPOItemHdr.pRowID = QRPOItemMoreParamDtl_Save.QRPOItemHdrID " & _
                "                               AND QRPOItemHdr.QRHdrID = '" & strQRHdrID & "' " & _
                "                         ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Images -----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemDtl_Image " & _
                " WHERE QRPOItemHdrID in (Select QRPOItemHdr.pRowID FROM QRPOItemHdr " & _
                "                           WHERE QRPOItemHdr.pRowID = QRPOItemDtl_Image.QRPOItemHdrID " & _
                "                               AND QRPOItemHdr.QRHdrID = '" & strQRHdrID & "' " & _
                "                         ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Qualilty Parameter -----------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRQualiltyParameterFields Where QRHdrID = '" & strQRHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRQualiltyParameterFields " & _
                " WHERE QRPOItemHdrID in (Select QRPOItemHdr.pRowID FROM QRPOItemHdr " & _
                "                           WHERE QRPOItemHdr.pRowID = QRQualiltyParameterFields.QRPOItemHdrID " & _
                "                               AND QRPOItemHdr.QRHdrID = '" & strQRHdrID & "' " & _
                "                         ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Ship To & Size Detail ---------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemShipToSizeDtl " & _
                " Where QRPOItemShipToSizeDtl.QRPOItemDtlID in (Select QRPOItemDtl.pRowID " & _
                "           From QRPOItemDtl " & _
                "           Where QRPOItemDtl.pRowID = QRPOItemShipToSizeDtl.QRPOItemDtlID " & _
                "               And QRPOItemDtl.QRHdrID = '" & strQRHdrID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Size Detail -------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemSizeDtl " & _
                " Where QRPOItemSizeDtl.QRPOItemDtlID in (Select QRPOItemDtl.pRowID " & _
                "           From QRPOItemDtl " & _
                "           Where QRPOItemDtl.pRowID = QRPOItemSizeDtl.QRPOItemDtlID " & _
                "               And QRPOItemDtl.QRHdrID = '" & strQRHdrID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Ship To Detail ----------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemShipToDtl " & _
                " Where QRPOItemShipToDtl.QRPOItemDtlID in (Select QRPOItemDtl.pRowID " & _
                "           From QRPOItemDtl " & _
                "           Where QRPOItemDtl.pRowID = QRPOItemShipToDtl.QRPOItemDtlID " & _
                "               And QRPOItemDtl.QRHdrID = '" & strQRHdrID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Intimation Details -----------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOIntimationDetails WHERE QRHdrID = '" & strQRHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------


        ' -- Fitness Check ----------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemFitnessCheck " & _
                " WHERE QRPOItemHdrID in (Select QRPOItemHdr.pRowID FROM QRPOItemHdr " & _
                "                           WHERE QRPOItemHdr.pRowID = QRPOItemFitnessCheck.QRPOItemHdrID " & _
                "                               AND QRPOItemHdr.QRHdrID = '" & strQRHdrID & "' " & _
                "                         ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------


        ' -- QR PO Item More Details ------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemDtl0 WHERE QRHdrID = '" & strQRHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Detail ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemDtl Where QRHdrID = '" & strQRHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        '-------------------------- Added By Amit Tiwari on 28-Apr-2015 --------------------------------------------
        ' -- QR PO Shade Inspection Header ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemDtl_FIShadeInspection Where QRHdrID = '" & strQRHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Physical Parameter Header ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemDtl_FIPhysicalParameter Where QRHdrID = '" & strQRHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Defect CheckList Header ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemDtl_FIDefectCheckLists Where QRHdrID = '" & strQRHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------
        ' -------------------------------- Added By Amit Tiwari on 28-Apr-2015 -----------------------------------------

        ' -- QR PO Item Header ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRPOItemHdr Where QRHdrID = '" & strQRHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- PO QA Status History ---------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete FROM POQAStatusHistory " & _
                " where InspectionID = '" & Trim(strQRHdrID) & "' AND Type='21'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR Comments ------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRFeedBackComments where QRHdrID = '" & strQRHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Observation ------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteUDPs("71", strQRHdrID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Comments ---------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteComment("71", strQRHdrID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Enclosures -------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteEnclosures("71", strQRHdrID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Production Status ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRProductionStatus where QRHdrID = '" & strQRHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Quality Report Header --------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QRFeedbackHdr where pRowID = '" & strQRHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return False
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return True
        End If
    End Function
    Public Function RemoveQualityReportItem(ByVal strQRHdrID As String, ByVal strQRDtlID As String, Optional ByVal intDelete As Integer = 0) As Boolean
        If Trim(strQRHdrID) = "" OrElse Trim(strQRDtlID) = "" Then Return False
        Dim intCanDelete As Int16
        Dim DataSet As DataSet
        Dim strNextQRPOItemDtlRowID As String

        intCanDelete = 0 : strNextQRPOItemDtlRowID = ""

        If intDelete < 1 Then
            strQry = "SELECT TOP 1 QRItem.pRowID " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID  " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " WHERE QRItem.QRHdrID = '" & strQRHdrID & "' " & _
                "   AND QRItem.pRowID <> '" & strQRDtlID & "'  " & _
                "   ORDER BY QRItem.pRowID DESC "
            DataSet = CommonFxn.GetData(strQry)
            If Not IsNothing(DataSet) AndAlso DataSet.Tables.Count > 0 AndAlso DataSet.Tables(0).Rows.Count > 0 Then strNextQRPOItemDtlRowID = Trim(DataSet.Tables(0).Rows(0).Item("pRowID"))
        End If
        CommonFxn.ExecuteQuery("Begin Tran")

        ' -- Audit Worksheet - Piece Wise -------------------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRAuditWorksheetDetails SET QRPOItemDtlRowID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlRowID = '" & strQRDtlID & "' "
            Else : strQry = "Delete From QRAuditWorksheetDetails where QRPOItemDtlRowID = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Audit Worksheet - Batch Wise -------------------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRAuditBatchDetails SET QRPOItemDtlRowID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlRowID = '" & strQRDtlID & "' "
            Else : strQry = "Delete From QRAuditBatchDetails where QRPOItemDtlRowID = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Packaging Appearance - Label Description -------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRPOItemDtl_PKG_App_Details SET QRPOItemDtlID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlID = '" & strQRDtlID & "' "
            Else : strQry = "Delete From QRPOItemDtl_PKG_App_Details where QRPOItemDtlID  = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Sample Purpose ---------------------------------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRPOItemDtl_Sample_Purpose SET QRPOItemDtlID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlID = '" & strQRDtlID & "' "
            Else : strQry = "Delete From QRPOItemDtl_Sample_Purpose where QRPOItemDtlID  = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- On-site Test - Measurements --------------------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRPOItemDtl_OnSite_Test SET QRPOItemDtlID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlID = '" & strQRDtlID & "' "
            Else : strQry = "DELETE FROM QRPOItemDtl_OnSite_Test where QRPOItemDtlID  = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Item Measurement -------------------------------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRPOItemDtl_ItemMeasurement SET QRPOItemDtlID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlID = '" & strQRDtlID & "' "
            Else : strQry = "Delete From QRPOItemDtl_ItemMeasurement where QRPOItemDtlID  = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Qualilty Parameter -----------------------------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRQualiltyParameterFields SET QRPOItemDtlID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlID = '" & strQRDtlID & "' "
            Else : strQry = "Delete From QRQualiltyParameterFields where QRPOItemDtlID  = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item More Details ------------------------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRPOItemDtl0 SET QRPOItemDtlID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlID = '" & strQRDtlID & "' "
            Else : strQry = "Delete FROM QRPOItemDtl0 WHERE QRPOItemDtlID  = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Images -----------------------------------------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRPOItemDtl_Image SET QRPOItemDtlID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlID = '" & strQRDtlID & "' "
            Else : strQry = "Delete From QRPOItemDtl_Image where QRPOItemDtlID  = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Update PO TnA ----------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(ResetQROnePOTnA(strQRDtlID), 0, -1)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Ship To & Size Detail ---------------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRPOItemShipToSizeDtl SET QRPOItemDtlID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlID = '" & strQRDtlID & "' "
            Else : strQry = "Delete From QRPOItemShipToSizeDtl Where QRPOItemDtlID = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Size Detail -------------------------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRPOItemSizeDtl SET QRPOItemDtlID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlID = '" & strQRDtlID & "' "
            Else : strQry = "Delete From QRPOItemSizeDtl  Where QRPOItemDtlID = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Ship To Detail ----------------------------------
        If intCanDelete >= 0 Then
            If Trim(strNextQRPOItemDtlRowID) <> "" Then
                strQry = "UPDATE QRPOItemShipToDtl SET QRPOItemDtlID = '" & strNextQRPOItemDtlRowID & "' WHERE QRPOItemDtlID = '" & strQRDtlID & "' "
            Else : strQry = "Delete From QRPOItemShipToDtl  Where QRPOItemDtlID = '" & strQRDtlID & "' "
            End If
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Detail ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl Where pRowID = '" & strQRDtlID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return False
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return True
        End If
    End Function

    Private Function RemoveQualityReportItemHdr(ByVal strQRHdrID As String, ByVal strQRPOItemHdrID As String) As Boolean
        If Trim(strQRHdrID) = "" OrElse Trim(strQRPOItemHdrID) = "" Then Return False
        Dim intCanDelete As Int16

        ' -- Check If QR PO Item Header has POs -------------------------
        intCanDelete = Val(FrontObject.RetrieveInfo("QRPOItemDtl", "QRPOItemHdrID = '" & strQRPOItemHdrID & "'", "COUNT(*)"))
        If intCanDelete > 0 Then Return True
        ' ---------------------------------------------------------------

        ' -- Update Default Digital Image -------------------------------
        If intCanDelete >= 0 Then
            strQry = " Update QRPOItemHdr Set DefaultImageRowID = NULL WHERE pRowID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Audit Worksheet - Batch Wise -------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRAuditBatchDetails WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Packaging Appearance - Label Description -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_PKG_App_Details WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Sample Purpose ---------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_Sample_Purpose WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- On-site Test - Measurements --------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_OnSite_Test WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Item Measurement -------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_ItemMeasurement WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Product Specification --------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_ProdSpecs WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Material Inspection ----------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_MaterialInspectionDtl WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- More Parameter ---------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemMoreParamDtl_Save WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Images -----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl_Image WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Qualilty Parameter -----------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRQualiltyParameterFields WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Fitness Check ----------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemFitnessCheck WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Header ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE From QRPOItemHdr Where pRowID = '" & Trim(strQRPOItemHdrID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        Return intCanDelete >= 0
    End Function

    Public Function RemoveQualityReportItemDtl(ByVal strQRHdrID As String, ByVal strQRPOItemHdrID As String, ByVal strQRPOItemDtlID As String) As Boolean
        If Trim(strQRHdrID) = "" OrElse Trim(strQRPOItemHdrID) = "" OrElse Trim(strQRPOItemDtlID) = "" Then Return False
        Dim intCanDelete As Int16

        intCanDelete = 0

        '  CommonFxn.ExecuteQuery("Begin Tran")
        ' -- Update PO TnA ----------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(ResetQROnePOTnA(strQRPOItemDtlID), 0, -1)
        End If
        ' ---------------------------------------------------------------

        ' -- Audit Worksheet - Piece Wise -------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRAuditWorksheetDetails Where QRPOItemDtlRowID = '" & strQRPOItemDtlID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Ship To & Size Detail ---------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemShipToSizeDtl WHERE QRPOItemDtlID = '" & Trim(strQRPOItemDtlID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Size Detail -------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemSizeDtl Where QRPOItemDtlID = '" & Trim(strQRPOItemDtlID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Ship To Detail ----------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemShipToDtl  Where QRPOItemDtlID = '" & Trim(strQRPOItemDtlID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item More Details ------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete FROM QRPOItemDtl0 WHERE QRPOItemDtlID = '" & Trim(strQRPOItemDtlID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Detail ------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From QRPOItemDtl Where pRowID = '" & Trim(strQRPOItemDtlID) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- QR PO Item Header ------------------------------------------
        If intCanDelete >= 0 Then
            If Not RemoveQualityReportItemHdr(strQRHdrID, strQRPOItemHdrID) Then intCanDelete = -1
        End If
        ' ---------------------------------------------------------------
        Return intCanDelete >= 0
    End Function
    Public Function ResetQRAllPOTnA(ByVal strQRHdrID As String) As Boolean
        Dim strQry As String
        Dim intLoop As Integer
        Dim dtQRItemDtl As DataTable
        ' -- Load Inspection Report PO Item Details ------------------------
        strQry = " Select QRHdr.ActivityID, QRItem.POItemDtlRowID, ISNULL(POTnA.pRowID,'') As POTnARowID " & _
            " From QRPOItemDtl QRItem " & _
            " Inner Join QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID " & _
            " Left Join POTnA on POTnA.POItemDtlRowID = QRItem.POItemDtlRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
            " Where QRItem.QRHdrID = '" & strQRHdrID & "' " & _
            " Order By QRItem.pRowID "
        ds = CommonFxn.GetData(strQry)
        dtQRItemDtl = ds.Tables(0)
        ' ------------------------------------------------------------------

        ' ---- If this is the only Inspection, Reset PO TnA ----------------
        For intLoop = 0 To dtQRItemDtl.Rows.Count - 1
            If Not ResetQROnePOTnA(strQRHdrID, dtQRItemDtl.Rows(intLoop).Item("ActivityID"), dtQRItemDtl.Rows(intLoop).Item("POItemDtlRowID"), dtQRItemDtl.Rows(intLoop).Item("POTnARowID")) Then
                Return False
            End If
        Next
        ' ------------------------------------------------------------------

        Return True
    End Function
    Public Function ResetQROnePOTnA(ByVal strQRDtlID As String) As Boolean
        Dim strQry As String

        ' ---- If this is the only Inspection, Reset PO TnA ----------------
        strQry = " Select QRItem.QRHdrID, QRHdr.ActivityID, POItemDtl.pRowID AS POItemDtlRowID, POTnA.pRowID As POTnARowID " & _
            " FROM QRPOItemDtl QRItem " & _
            " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
            " INNER Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
            " WHERE QRItem.pRowID = '" & strQRDtlID & "' "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count > 0 Then
            Return ResetQROnePOTnA(Trim(ds.Tables(0).Rows(0).Item("QRHdrID")), Trim(ds.Tables(0).Rows(0).Item("ActivityID")), Trim(ds.Tables(0).Rows(0).Item("POItemDtlRowID")), Trim(ds.Tables(0).Rows(0).Item("POTnARowID")))
        End If
        ' ------------------------------------------------------------------

        Return True
    End Function
    Public Function ResetQROnePOTnA(ByVal strQRHdrID As String, ByVal strQRActivity As String, ByVal strPOItemDtlRowID As String, ByVal strPOTnARowID As String) As Boolean
        Dim strQry As String

        ' ---- If this is the only Inspection, Reset PO TnA ----------------
        strQry = " Select QRPOItemDtl.QRHdrID From QRPOItemDtl " & _
            "       Inner Join QRFeedbackhdr QRHdr on QRHdr.pRowID = QRPOItemDtl.QRHdrID " & _
            "       Inner Join POItemDtl on POItemDtl.pRowID = QRPOItemDtl.POItemDtlRowID " & _
            "       Where QRHdr.pRowID <> '" & strQRHdrID & "' " & _
            "           And QRHdr.ActivityID = '" & strQRActivity & "' " & _
            "           And QRHdr.Status in ('40','45','50') " & _
            "           And QRPOItemDtl.FurtherInspectionReqd = 0 " & _
            "           And QRPOItemDtl.POItemDtlRowID = '" & strPOItemDtlRowID & "' "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then
            strQry = " Update POTnA Set ActualDt = null, " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strPOTnARowID & "'"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        End If
        ' ------------------------------------------------------------------
        Return True
    End Function

    Public Function SetQRStatus(ByVal strNewStatus As String, ByVal strQRHdrID As String) As Boolean
        Dim strQry, strStatus As String
        Dim intLoop As Integer
        Dim DataSet As DataSet


        '    '' ---- If this is the only Inspection, Reset PO TnA ----------------
        strQry = " Select QRPOItemDtl.QRHdrID, QRHdr.Status, ISNull(QRPOItemDtl.POTnARowID,'') As POTnARowID, " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, " & _
                " ISNULL(gActivity.MainDescr,'') As Activity, QRHdr.InspectionDt, " & _
                " ISNULL(QRHdr.QRID,'') as QRID, ISNULL(shQR.UserName,'') As QR, " & _
                " ISNULL(QRHdr.InspectorID, '') as InspectorID, ISNULL(sdQR.UserName,'') as Inspector " & _
                " From QRPOItemDtl " & _
                " Inner Join QRFeedbackhdr QRHdr on QRHdr.pRowID = QRPOItemDtl.QRHdrID " & _
                " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId  " & _
                " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " Where QRPOItemDtl.QRHdrID = '" & strQRHdrID & "' "
        DataSet = CommonFxn.GetData(strQry)

        If DataSet.Tables(0).Rows.Count < 1 Then Return False

        For intLoop = 0 To DataSet.Tables(0).Rows.Count - 1
            strStatus = Trim(DataSet.Tables(0).Rows(intLoop).Item("Status"))
            If Trim(strStatus) > "30" Then Return False
            If Trim(strStatus) = Trim(strNewStatus) Then Return True

            'Update Status

            If InStr("--10--20--00--", Trim(strNewStatus)) > 0 Then
                strQry = " Update QRFeedbackhdr Set Status = '" & Trim(strNewStatus) & "', " & _
                   " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                   " Where pRowID = '" & Trim(DataSet.Tables(0).Rows(intLoop).Item("QRHdrID")) & "'"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If

            'Making Comment String

            If Trim(strNewStatus) = "10" Then           ' Plan Ready
                strQry = "Inspection Planned." & Chr(34) & Chr(13) _
                    & Trim(DataSet.Tables(0).Rows(intLoop).Item("Activity")) & " Inspection " _
                    & " is planned for " & CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(intLoop).Item("InspectionDt"), intDtFormat, True) _
                    & " by " & Trim(DataSet.Tables(0).Rows(intLoop).Item("QR")) _
                    & IIf(Trim(Trim(DataSet.Tables(0).Rows(intLoop).Item("Inspector"))) = Trim(DataSet.Tables(0).Rows(intLoop).Item("QR")), "", " / " & Trim(DataSet.Tables(0).Rows(intLoop).Item("Inspector"))) _
                    & "."
            ElseIf Trim(strNewStatus) = "20" Then           ' Plan Aborted
                strQry = "Inspection Aborted." & Chr(34) & Chr(13) _
                    & Trim(DataSet.Tables(0).Rows(intLoop).Item("Activity")) & " Inspection " _
                    & " planned for " & CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(intLoop).Item("InspectionDt"), intDtFormat, True) _
                    & " by " & Trim(DataSet.Tables(0).Rows(intLoop).Item("QR")) _
                    & IIf(Trim(Trim(DataSet.Tables(0).Rows(intLoop).Item("Inspector"))) = Trim(DataSet.Tables(0).Rows(intLoop).Item("QR")), "", " / " & Trim(DataSet.Tables(0).Rows(intLoop).Item("Inspector"))) _
                    & " has been Aborted."
            Else                                                            ' Making A Plan or Feedback Inprogress
                strQry = ""
            End If

            'Insert Comment 
            If Trim(strQry) <> "" Then InsertComment("41", Trim(DataSet.Tables(0).Rows(intLoop).Item("POTnARowID")), strQry)

            'Update PO TnA

            If InStr("--10--", Trim(strNewStatus)) > 0 Then
                strQry = " Update POTnA Set  " & _
                    " EstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(intLoop).Item("InspectionDt"), intDtFormat), intDtFormat) & ", " & _
                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & Trim(DataSet.Tables(0).Rows(intLoop).Item("POTnARowID")) & "'"
                CommonFxn.ExecuteQuery(strQry)
            End If
        Next

        '    '    strQry = " Update POTnA Set ActualDt = null, " & _
        '    '        " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
        '    '        " Where pRowID = '" & strPOTnARowID & "'"
        '    '    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        '    'End If
        '    '' ------------------------------------------------------------------

        '    strQry = " Select QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrId, ISNULL(POTnA.pRowID,'') As POTnARowID, /*QRItem.POTnARowID, */ " & _
        '        " QRItem.AvailableQty, QRItem.AllowedInspectionQty, QRItem.InspectedQty, QRItem.AcceptedQty, QRItem.FurtherInspectionReqd, " & _
        '        " QRItem.CartonsPacked, QRItem.AllowedCartonInspection, QRItem.CartonsInspected, " & _
        '        " QRItem.CriticalDefect, QRItem.MajorDefect, QRItem.MinorDefect, " & _
        '        " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _ 
        '        " ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(PO.pRowID,'') As POID, " & _
        '        " PO.OrderType, ISNULL(genPOLvl.MainDescr,'') As POLevelDescr, " & _
        '        " ISNULL(PO.MRTeam,'') As MRTeam, ISNULL(shMR.UserName,'') As MRName, " & _
        '        " PO.ReciptDate, PO.BuyerPODt, Hdr.DeliveryDt, Hdr.ConfirmDelDt, Hdr.ExFactory, Hdr.ExtendedDt, " & _
        '        " ISNULL((Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
        '        "                   Where DlyExtn.POItemHdrID = Hdr.pRowID),0) As NoOfExtension, " & _
        '        " ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt) As LatestDelDt, " & _
        '        " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)) As ETD, POTnA.EstimatedDt, " & _
        '        " ISNULL(Hdr.pRowID,'') as POHdrRowID, ISNULL(Hdr.SizeGroupID,'') as POSizeGroupID, " & _
        '        " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
        '        " ISNULL(Dtl.pRowID,'') as PODtlRowID, ISNULL(Dtl.ItemID,'') as ItemID, Dtl.OrderQty, " & _
        '        " ISNULL(Hdr.ColorID,''), ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
        '        " ISNULL(Dtl.ColorID,''), ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
        '        " ISNULL(DtlItm.SizeGroupID,'') As ItemSizeGroupID, " & _
        '        " ISNULL((Select Top 1 gdSz.SizeGroupDescr From POItemDtlSizeDtl poSz " & _
        '        "           Inner Join GenSizeGroupMst gdSz on gdSz.pRowID = poSz.ItemSizeID " & _
        '        "           Where poSz.POItemDtlID = Dtl.pRowID And poSz.SetSizeID is null),'') As SizeDescr, " & _
        '        " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(gdProduct.MainDescr,'') As Product, Dtl.EndDt, " & _
        '        " ISNULL((Select Count(*) From POTnA a Where a.POItemDtlRowID = QRItem.POItemDtlRowID " & _
        '        "       And a.ActualDt is null And a.EstimatedDt is not null " & _
        '        "       And convert(varchar,a.EstimatedDt,112) < convert(varchar,POTnA.EstimatedDt,112) " & _
        '        "       And a.SubTeamID = POTnA.SubTeamID),0) As TnANotDoneCount, " & _
        '        " ISNULL((Select Count(*) From QRPOItemDtl AnyQRItem " & _
        '        "       Inner Join QRFeedbackhdr AnyQRHdr on AnyQRHdr.pRowID = AnyQRItem.QRHdrID " & _
        '        "                   And AnyQRHdr.ActivityID = QRHdr.ActivityID " & _
        '        "       Where AnyQRItem.POItemDtlRowID = QRItem.POItemDtlRowID " & _
        '        "       And AnyQRItem.QRHdrID <> QRItem.QRHdrID),0) as OtherQualityReportCount, " & _
        '        " ISNULL((Select SUM(Case " & _
        '        "                   When QRH.Status in ('00', '10') Then QRPO.OrderQty " & _
        '        "                   When QRH.Status in ('40','45','50') Then QRP.AcceptedQty " & _
        '        "                   Else QRP.AvailableQty " & _
        '        "               End) As EarlierInspected " & _
        '        "       From QRPOItemDtl QRP " & _
        '        "       Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID And QRH.ActivityID = QRHdr.ActivityID " & _
        '        "                   And QRH.Status in ('00','10','30','40','45','50') " & _
        '        "       Inner Join POItemDtl QRPO on QRPO.pRowID = QRP.POItemDtlRowID " & _
        '        "       Where QRP.POItemDtlRowID = QRItem.POItemDtlRowID " & _
        '        "           And QRP.QRHdrID <> QRItem.QRHdrID),0) as EarlierInspected, " & _
        '        " QRItem.SampleRqstHdrlRowID, ISNULL(SmplRqstHdr.OPQty,0) as MstPackQty, " & _
        '        " 0 As recDirty, 0 As RemoveFlag, PO.status as POStatus, Hdr.Status as ItemStatus" & _
        '        " From QRPOItemDtl QRItem " & _
        '        " Inner Join QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID " & _
        '        " Inner Join POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
        '        " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID  " & _
        '        " Inner Join POHdr PO on PO.pRowID = Hdr.POID  " & _
        '        " Left Join POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
        '        " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
        '        " Left join gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID " & _
        '        " Left join GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
        '        " Left join GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
        '        " Left join GenMst genPOLvl On genPOLvl.pGenRowID = PO.POLevelID " & _
        '        " Left join SampleRqstHdr SmplRqstHdr On SmplRqstHdr.pRowID = QRItem.SampleRqstHdrlRowID " & _
        '        " Left join SubTeamHeader shMR ON shMR.pRowID = PO.MRTeam " & _
        '        " Where QRItem.QRHdrID = '" & strpRowID & "' " & _
        '        " Order By QRItem.pRowID "

        '    DataSet = CommonFxn.GetData(strQry)
        '    dtItemHdr = DataSet.Tables(0)

        '    For intLoop = 0 To dtItemHdr.Rows.Count - 1
        '        ' ---- If Accepted Full - Update POTnA->Activity->ActualDt with InspectionDT ------------------------------------
        '        If dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") = 0 And InStr("--40--50--", Trim(strNewStatus)) > 0 Then
        '            strQry = " Update POTnA Set  " & _
        '                " ActualDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat), intDtFormat) & ", " & _
        '                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
        '                " Where pRowID = '" & dtItemHdr.Rows(intLoop).Item("POTnARowID") & "'"
        '            CommonFxn.ExecuteQuery(strQry)
        '        ElseIf InStr("--40--50--", Trim(strNewStatus)) < 1 Then
        '            ' ---- If this is the only Inspection, Reset PO TnA ----------------
        '            POFxn.ResetQROnePOTnA(dtHdr.Rows(0).Item("pRowID"), dtHdr.Rows(0).Item("ActivityID"), dtItemHdr.Rows(intLoop).Item("POItemDtlRowID"), dtItemHdr.Rows(intLoop).Item("POTnARowID"))
        '            ' ------------------------------------------------------------------
        '        End If
        '        ' ---------------------------------------------------------------------------------------------------------------

        '        ' ---- If Plan Ready - Update POTnA->Activity->TargetDt with InspectionDT ---------------------------------------
        '        'If InStr("--10--", Trim(strNewStatus)) > 0 Then
        '        '   ******************** Verify, if POTnA can be updated ********************
        '        '          If InspectionDt > POTnA.TnAEndDate Then Return False 
        '        '   *************************************************************************
        '        '    strQry = " Update POTnA Set  " & _
        '        '        " TargetDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat), intDtFormat) & ", " & _
        '        '        " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
        '        '        " Where pRowID = '" & dtItemHdr.Rows(intLoop).Item("POTnARowID") & "'"
        '        '    CommonFxn.ExecuteQuery(strQry)
        '        'End If
        '        ' ---------------------------------------------------------------------------------------------------------------

        '        ' ---- Update POTnA->Activity->Comments -------------------------------------------------------------------------
        '        If InStr("--40--50--", Trim(strNewStatus)) > 0 Then           ' Accepted or Accepted with Deviation
        '            strQry = "" & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection is " _
        '                & IIf(dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") = 0, "Completed", "Accepted")
        '            If dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed") _
        '                Or dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed") _
        '                Or dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed") Then
        '                strQry &= ", but Failed"
        '            End If
        '            strQry &= "." & Chr(13) & Chr(13)

        '            strQry &= "" & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
        '                & " is " & IIf(Trim(strNewStatus) = "50", "Accepted with Deviation", "Accepted") _
        '                & " on " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
        '                & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
        '                & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
        '                & Chr(13) & Chr(13)
        '            strQry &= "Summary:" _
        '                & Chr(13) & " PO Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("OrderQty"), "##,##0") & "," _
        '                & Chr(13) & " Balance Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected"), "##,##0") & "," _
        '                & Chr(13) & " Available Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("AvailableQty"), "##,##0") & "," _
        '                & Chr(13) & " Accepted Quantity: " & Format(dtItemHdr.Rows(intLoop).Item("AcceptedQty"), "##,##0") & ". " & Chr(13) & Chr(13)

        '            If dtItemHdr.Rows(intLoop).Item("AcceptedQty") > dtItemHdr.Rows(intLoop).Item("AvailableQty") Then
        '                strQry &= Chr(13) & "Accepted Quantity is MORE than the Available Quantity."
        '            End If
        '            If dtItemHdr.Rows(intLoop).Item("AcceptedQty") > dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected") Then
        '                strQry &= Chr(13) & "Accepted Quantity is MORE than the PO Balance Quantity."
        '            End If
        '            If dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("CriticalDefect") > 0 Then
        '                strQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("CriticalDefect"), "##,##0") & " pieces have Critical Defects."
        '            ElseIf dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("MajorDefect") > 0 Then
        '                strQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("MajorDefect"), "##,##0") & " pieces have Major Defects."
        '            ElseIf dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed") And dtItemHdr.Rows(intLoop).Item("MinorDefect") > 0 Then
        '                strQry &= Chr(13) & "Inspection is Failed due to " & Format(dtItemHdr.Rows(intLoop).Item("MinorDefect"), "##,##0") & " pieces have Minor Defects."
        '            End If

        '        ElseIf Trim(strNewStatus) = "60" Then           ' Rejected
        '            strQry = "Lot Rejected." & Chr(34) & Chr(13) _
        '                & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
        '                & " done on " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
        '                & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
        '                & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
        '                & " is Rejected."

        '        ElseIf Trim(strNewStatus) = "20" Then           ' Plan Aborted
        '            strQry = "Inspection Aborted." & Chr(34) & Chr(13) _
        '                & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
        '                & " planned for " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
        '                & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
        '                & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
        '                & " has been Aborted."

        '        ElseIf Trim(strNewStatus) = "10" Then           ' Plan Ready
        '            strQry = "Inspection Planned." & Chr(34) & Chr(13) _
        '                & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
        '                & " is planned for " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
        '                & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
        '                & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
        '                & "."
        '        Else                                                            ' Making A Plan or Feedback Inprogress
        '            strQry = ""
        '        End If
        '        If Trim(strQry) <> "" Then POFxn.InsertComment("41", dtItemHdr.Rows(intLoop).Item("POTnARowID"), strQry)
        '        ' ---------------------------------------------------------------------------------------------------------------
        '    Next

        Return True
    End Function

    Public Function SetQRStatus1(ByVal strNewStatus As String, ByVal strQRHdrID As String) As Boolean
        Dim strQry, strStatus As String
        Dim intLoop As Integer
        Dim DataSet As DataSet
        Dim dtHdr, dtItemHdr As DataTable

        '    '' ---- If this is the only Inspection, Reset PO TnA ----------------
        strQry = " Select QRHdr.pRowID, ISNULL(QRHdr.Status, '') as Status, " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity, " & _
                " ISNULL(QRHdr.InspectorID, '') as InspectorID, ISNULL(sdQR.UserName,'') as Inspector, " & _
                " ISNULL(QRHdr.QRID,'') as QRID, ISNULL(shQR.UserName,'') As QR, QRHdr.InspectionDt " & _
                " From QRFeedbackhdr QRHdr " & _
                " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId  " & _
                " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                " Where QRHdr.pRowID = '" & strQRHdrID & "'"
        ' ------------------------------------------------------------------

        ' -- Load Inspection Report PO Item Details ------------------------
        strQry &= "               " & Chr(253) & "                " & _
            " Select QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrId, ISNULL(POTnA.pRowID,'') As POTnARowID, " & _
            " 0 As recDirty, 0 As RemoveFlag, QRHdr.Status as ItemStatus " & _
            " From QRPOItemDtl QRItem " & _
            " Inner Join QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID " & _
            " Inner Join POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
            " Left Join POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
            " Where QRItem.QRHdrID = '" & strQRHdrID & "' " & _
            " Order By QRItem.pRowID "

        DataSet = CommonFxn.GetData(strQry)
        dtHdr = DataSet.Tables(0)
        dtItemHdr = DataSet.Tables(1)

        If dtItemHdr.Rows.Count < 1 Then Return False

        For intLoop = 0 To dtItemHdr.Rows.Count - 1
            strStatus = Trim(dtHdr.Rows(0).Item("Status"))
            If Trim(strStatus) > "30" Then Return False
            If Trim(strStatus) = Trim(strNewStatus) Then Return True

            'Update Status

            If InStr("--10--20--00--", Trim(strNewStatus)) > 0 Then
                strQry = " Update QRFeedbackhdr Set Status = '" & Trim(strNewStatus) & "', " & _
                   " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                   " Where pRowID = '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If

            'Making Comment String

            If Trim(strNewStatus) = "10" Then           ' Plan Ready
                strQry = "Inspection Planned." & Chr(34) & Chr(13) _
                    & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                    & " is planned for " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
                    & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                    & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                    & "."
            ElseIf Trim(strNewStatus) = "20" Then           ' Plan Aborted
                strQry = "Inspection Aborted." & Chr(34) & Chr(13) _
                    & Trim(dtHdr.Rows(0).Item("Activity")) & " Inspection " _
                    & " planned for " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat, True) _
                    & " by " & Trim(dtHdr.Rows(0).Item("QR")) _
                    & IIf(Trim(Trim(dtHdr.Rows(0).Item("Inspector"))) = Trim(dtHdr.Rows(0).Item("QR")), "", " / " & Trim(dtHdr.Rows(0).Item("Inspector"))) _
                    & " has been Aborted."
            Else                                                            ' Making A Plan or Feedback Inprogress
                strQry = ""
            End If

            'Insert Comment 
            If Trim(strQry) <> "" Then InsertComment("41", Trim(dtItemHdr.Rows(intLoop).Item("POTnARowID")), strQry)

            'Update PO TnA

            If InStr("--10--", Trim(strNewStatus)) > 0 Then
                strQry = " Update POTnA Set  " & _
                    " EstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat), intDtFormat) & ", " & _
                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & Trim(dtItemHdr.Rows(intLoop).Item("POTnARowID")) & "'"
                CommonFxn.ExecuteQuery(strQry)
            End If
        Next
        Return True
    End Function
    Public Function SetQRApproveStatus(ByVal strQRHdrID As String, Optional ByVal blnApprove As Boolean = False, Optional ByVal ApprovalDate As String = "") As Boolean
        Dim strQry As String
        Dim DataSet As DataSet

        ' --- Verify Approval Status ---------------------------------------
        strQry = " Select pRowID From QRFeedbackhdr QRHdr " & _
            " Where QRHdr.pRowID = '" & strQRHdrID & "' "
        If blnApprove Then
            strQry &= " And recApproveDT is null and Status in ('40','45','50','60','62','65') "
        Else
            strQry &= " And recApproveDT is not null "
        End If
        DataSet = CommonFxn.GetData(strQry)
        If DataSet.Tables(0).Rows.Count < 1 Then Return False
        ' ------------------------------------------------------------------

        ' --- Set Approval Status ------------------------------------------
        strQry = " Update QRFeedbackhdr Set " & _
            " recApproveDt = " & IIf(blnApprove, IIf(Not String.IsNullOrEmpty(ApprovalDate), ApprovalDate, "getDate()"), "null") & ", " & _
           " recApproveUser = " & IIf(blnApprove, "'" & CommonFxn.User.ID & "'", "null") & " " & _
           " Where pRowID = '" & strQRHdrID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' ------------------------------------------------------------------

        Return True
    End Function
#End Region

#End Region

#Region " Delete Test Report "
    Public Function RemoveTestReport(ByVal strTRID As String) As Boolean
        Dim intCanDelete As Int16
        intCanDelete = 0
        CommonFxn.ExecuteQuery("Begin Tran")

        ' -- Test Report Header -----------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete from  POTnATesting where pRowID = '" & strTRID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return False
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return True
        End If
    End Function
#End Region

#Region " Packing Support Function "
    Public Function RemovePacking(ByVal strPackHdrID As String) As Boolean
        Dim intCanDelete As Int16
        intCanDelete = 0
        CommonFxn.ExecuteQuery("Begin Tran")

        ' -- Packing Cartoon Item Detail -------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From PackingItemDtl " & _
                "       Where PackingItemDtl.CartonHdrID in (Select PackingDtl.pRowID " & _
                "                   From PackingDtl " & _
                "                   Where PackingDtl.pRowID = PackingItemDtl.CartonHdrID " & _
                "                       And PackingDtl.PackHdrID = '" & strPackHdrID & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Packing Carton Detail --------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From PackingDtl Where PackHdrID = '" & strPackHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- U D Ps -----------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteUDPs("36", strPackHdrID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Comments ---------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteComment("36", strPackHdrID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Enclosures -------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteEnclosures("36", strPackHdrID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Packing Header ---------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete from PackingHdr Where pRowID = '" & strPackHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return False
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return True
        End If
    End Function

#End Region

#Region " Invoice Support Function "
    Public Function GetLRTeamMode(ByVal strInvHdrAlias As String, ByVal strUserID As String, Optional ByVal strInvDtlAlias As String = "") As String
        Dim strView As String
        strView = " Select Min(Case trx.UserType When '05' Then '00' Else trx.UserType End) " & _
            " From (Select Min(tbl.UserType) As UserType From InvoicePODtl " & _
            "	        Inner Join POItemHdr on POItemHdr.pRowID = InvoicePODtl.POItemHdrID " & _
            "	        Inner Join (Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '01' And UT.SubTeamID = PO.MRTeam And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '02' And UT.SubTeamID = PO.LRID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '03' And UT.SubTeamID = PO.QRID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '04' And UT.SubTeamID = PO.QPAID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '00' And UT.SubTeamID = PO.TeamID And UT.UserID = '" & strUserID & "') tbl " & _
            "               On tbl.pRowID = POItemHdr.POID " & _
            "	        Where InvoicePODtl.InvHdrID = " & strInvHdrAlias & ".pRowID " & _
            "               " & IIf(Trim(strInvDtlAlias) = "", "", " And InvoicePODtl.pRowID = " & strInvDtlAlias & ".pRowID ") & " "
        If Trim(strInvDtlAlias) = "" Then
            strView &= "                   UNION              " & _
                "       Select '00' From UserTeams Where UserType = '02' And SubTeamID = " & strInvHdrAlias & ".LRID And UserID = '" & strUserID & "' "
        End If

        strView &= "                   UNION              " & _
            "	    Select '00' From UserTeams Where UserType = '05' And UserID = '" & strUserID & "') trx "
        Return strView
    End Function
    Public Function GetAssoLRTeamMode(ByVal strInvHdrAlias As String, ByVal strUserID As String, Optional ByVal strInvDtlAlias As String = "") As String
        Dim strView As String
        strView = " Select Min(Case trx.UserType When '05' Then '00' Else trx.UserType End) " & _
            " From (Select Min(tbl.UserType) As UserType From VEndorInvPODtl " & _
            "	        Inner Join POItemHdr on POItemHdr.pRowID = VEndorInvPODtl.POItemHdrID " & _
            "	        Inner Join (Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '01' And UT.SubTeamID = PO.MRTeam And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '02' And UT.SubTeamID = PO.LRID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '03' And UT.SubTeamID = PO.QRID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '04' And UT.SubTeamID = PO.QPAID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '00' And UT.SubTeamID = PO.TeamID And UT.UserID = '" & strUserID & "') tbl " & _
            "               On tbl.pRowID = POItemHdr.POID "
        ' ''"	        Where VendorInvPODtl.InvHdrID = " & strInvHdrAlias & ".pRowID " & _
        '"               " & IIf(Trim(strInvDtlAlias) = "", "", " And VendorInvPODtl.pRowID = " & strInvDtlAlias & ".pRowID ") & " "
        If Trim(strInvDtlAlias) = "" Then
            strView &= "                   UNION              " & _
                "       Select '00' From UserTeams Where UserType = '02' And SubTeamID = " & strInvHdrAlias & ".LRID And UserID = '" & strUserID & "' "
        End If

        strView &= "                   UNION              " & _
            "	    Select '00' From UserTeams Where UserType = '05' And UserID = '" & strUserID & "') trx "
        Return strView
    End Function
    Public Function GetShippablePOView(Optional ByVal AllPO As Boolean = False, Optional ByVal OpenPOOnly As Boolean = False) As String
        Dim strSQL, strView, strValue As String

        ' ------- Inspected-T-D - Only for Coordination Order --------
        If CommonFxn.GetValidationValue(38) = 1 Then                ' Aginst Inspection done in PO TnA
            strValue = " (Case " & _
                "   When (Select Count(*) From POItemDtl pDtl " & _
                "           Inner Join POTnA pTnA on pTnA.POItemDtlRowID = pDtl.pRowID " & _
                "                   And pTnA.ActivityID = 'SYS0000003' And pTnA.ActualDt is not null " & _
                "           Where pDtl.POItemHdrID = POItemHdr.pRowID) > 0 " & _
                "   Then POItemHdr.Qty Else 0 End) "
        Else            ' If CommonFxn.GetValidationValue(38) = 0 Then                ' Aginst QR
            strValue = " ISNULL((Select MIN(ISNULL(tbl.AcceptedQty,0) / (Case When QRPO.QtySet <= 0 Then 1 Else QRPO.QtySet End)) As AcceptedSetQty " & _
                " 	    From POItemDtl QRPO " & _
                " 	    Left Join (Select QRP.POItemDtlRowID, Sum(QRP.AcceptedQty) As AcceptedQty From QRPOItemDtl QRP " & _
                " 		        Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID " & _
                "                           And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45','50') " & _
                " 		        Group by QRP.POItemDtlRowID) tbl On tbl.POItemDtlRowID = QRPO.pRowID " & _
                " 	    Where QRPO.POItemHdrID = POItemHdr.pRowID),0) "
        End If
        ' ------------------------------------------------------------

        ' ------------Load PO Item details----------------------------
        strView = " Select POHdr.pRowID As POID, POItemHdr.pRowID As POItemHdrID, " & _
            " ShippedTD = ISNULL((Select Sum(AnyInvItem.ShippedQty) From InvoicePODtl AnyInvItem " & _
            " 	    Inner Join InvoiceHdr AnyInvHdr on AnyInvHdr.pRowID = AnyInvItem.InvHdrID " & _
            "         	    And AnyInvHdr.Status in ('00', '20') " & _
            " 	    Where AnyInvItem.POItemHdrID = POItemHdr.pRowID),0), " & _
            " InspectedTD = (Case When Convert(int, POHdr.POType) > 20 Or " & Val(CommonFxn.GetValidationValue(38)) & " > 1 " & _
            "                       Then POItemHdr.Qty Else " & strValue & " End), " & _
            " ISNULL(POItemHdr.Qty,0) As OrderQty " & _
            " From POHdr " & _
            " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
            " Where 1=1 "

        If OpenPOOnly Then
            strView &= " And Convert(int, POHdr.Status) in (0,20) And POItemHdr.Status in (0,20) "
        End If
        ' If Not AllPO Then strView &= " And Convert(int,POHdr.Status) = 0 And POItemHdr.Status = 0 "
        ' -- Associate Login -------------------------------------
        If CommonFxn.User.ContactType = 1 Then          ' Customer
            strView &= " And POHdr.CustomerID = '" & Trim(CommonFxn.User.ContactID) & "' "
        ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
            strView &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' And (Convert(int, POHdr.POType) < 20 Or Convert(int, POHdr.POType) > 50) "
        End If
        ' --------------------------------------------------------

        ' --- To Load POs having Balance Qty to Ship ----------------
        If Not AllPO Then
            strSQL = " Select tbl.POID, tbl.POItemHdrID, tbl.OrderQty, tbl.InspectedTD, tbl.ShippedTD " & _
                " From (" & strView & ") tbl " & _
                " Where tbl.OrderQty > tbl.ShippedTD "
            If CommonFxn.GetValidationValue(38) < 2 Then
                strSQL &= "And tbl.InspectedTD > tbl.ShippedTD "
            End If
        Else : strSQL = strView
        End If
        ' --------------------------------------------------------

        Return strSQL
    End Function
    Public Function RemoveAssoInvoice(ByVal strInvoiceID As String) As String
        Dim intCanDelete As Int16
        intCanDelete = 0
        CommonFxn.ExecuteQuery("Begin Tran")

        If intCanDelete >= 0 Then
            strQry = " Delete  from dbo.VendorInvPackPOItemDtl " & _
                   "    where VendorInvPackPOItemDtl.InvPoItemDtlId in (Select VendorInvPODtl.pRowID  " & _
                   "    From VendorInvPODtl   Where VendorInvPODtl.pRowID = VendorInvPackPOItemDtl.InvPoItemDtlId " & _
                   "   And VendorInvPODtl.InvHdrID = '" & strInvoiceID & "' )"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- Invoice PO Item Size Detail -------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From VendorInvPOSizeDtl " & _
                "       Where VendorInvPOSizeDtl.InvPODtlID in (Select VendorInvPODtl.pRowID " & _
                "                   From VendorInvPODtl " & _
                "                   Where VendorInvPODtl.pRowID = VendorInvPOSizeDtl.InvPODtlID " & _
                "                       And VendorInvPODtl.InvHdrID = '" & strInvoiceID & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- PO Log Status History ---------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From POQAStatusHistory " & _
                " where InspectionID = '" & Trim(strInvoiceID) & "'  and Type='22'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Invoice PO Community Detail --------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete IPC From VendorInvPOCommodities IPC " & _
                " Inner Join VendorInvPODtl IPD On IPD.pRowID = IPC.InvPODtlID " & _
                " Where IPD.InvHdrID = '" & strInvoiceID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Invoice PO Item Detail -------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From VendorInvPODtl Where InvHdrID = '" & strInvoiceID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Invoice Packing Detail -------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From VendorInvPack Where InvHdrID = '" & strInvoiceID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- U D Ps -----------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteUDPs("66", strInvoiceID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Comments ---------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteComment("66", strInvoiceID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Enclosures -------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteEnclosures("66", strInvoiceID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Invoice Header ---------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete from VendorInvHdr where pRowID = '" & strInvoiceID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Invoice"
        End If

        CommonFxn.ExecuteQuery("Commit Tran")
        Return ""
    End Function


    Public Function RemoveInvoice(ByVal strInvoiceID As String) As String
        Dim intCanDelete As Int16
        intCanDelete = 0
        CommonFxn.ExecuteQuery("Begin Tran")

        ' -- Invoice PO Item Size Detail -------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From InvoicePOSizeDtl " & _
                "       Where InvoicePOSizeDtl.InvPODtlID in (Select InvoicePODtl.pRowID " & _
                "                   From InvoicePODtl " & _
                "                   Where InvoicePODtl.pRowID = InvoicePOSizeDtl.InvPODtlID " & _
                "                       And InvoicePODtl.InvHdrID = '" & strInvoiceID & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- PO Log Status History ---------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From POQAStatusHistory " & _
                " where InspectionID = '" & Trim(strInvoiceID) & "'  and Type='22'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Invoice PO Community Detail --------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete IPC From InvoicePOCommodities IPC " & _
                " Inner Join InvoicePODtl IPD On IPD.pRowID = IPC.InvPODtlID " & _
                " Where IPD.InvHdrID = '" & strInvoiceID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Update Shipped Qty. in POItemHdr - By Mohit on 30 Sep 2015 -
        If intCanDelete >= 0 Then
            strQry = " Update POItemHdr Set " & _
                " ShippedQty = Case When (ISNULL(POItemHdr.ShippedQty,0) > ISNULL(inv.ShippedQty,0)) Then (ISNULL(POItemHdr.ShippedQty,0) - ISNULL(inv.ShippedQty,0)) Else 0 End," & _
                " ShippedValue = Case When ISNULL(POItemHdr.ShippedValue,0) > 0 Then POItemHdr.ShippedValue - ISNULL(inv.ShippedQty * ISNULL(inv.AvgPrice,inv.NetPrice),0) Else 0 End, " & _
                " recDt = getDate(), " & _
                " recUser = '" & CommonFxn.User.ID & "'" & _
                " From POItemHdr " & _
                " Inner Join InvoicePODtl inv On inv.POItemHdrID = POItemHdr.pRowID And inv.recEnable = 1 " & _
                " Inner Join InvoiceHdr InvHdr On InvHdr.pRowID = inv.InvHdrID " & _
                " Where InvHdr.pRowID = '" & strInvoiceID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Update Shipping Info - By Mohit on 30 Sep 2015 -------------
        If intCanDelete >= 0 Then
            strQry = " Update POItemHdrShipToDtl Set " & _
                " ShippedQty = Case When ISNULL(ship.ShippedQty,0) > ISNULL(iDtl.ShippedQty,0) Then (ISNULL(ship.ShippedQty,0) - ISNULL(iDtl.ShippedQty,0)) Else 0 End, " & _
                " ShippedValue = Case When ISNULL(ship.ShippedValue,0) > 0 Then ISNULL(ship.ShippedValue,0) - ISNULL(iDtl.ShippedQty * ISNULL(iDtl.AvgPrice,iDtl.NetPrice),0) Else 0 End " & _
                " From POItemHdrShipToDtl ship" & _
                " Inner Join InvoicePODtl iDtl ON iDtl.POItemHdrID = ship.POItemHdrID " & _
                " Inner Join InvoiceHdr iHdr ON iHdr.pRowID = iDtl.InvHdrID And iHdr.ShipTo = ship.ShipToID " & _
                " Where iHdr.pRowID = '" & strInvoiceID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Update PO Advance Status - By Mohit on 09 Oct 2015 ---------
        If intCanDelete >= 0 Then
            strQry = " Update POHdr Set " & _
                " advPayment_Status = 1 ," & _
                " recDt = getDate(), " & _
                " recUser = '" & CommonFxn.User.ID & "'" & _
                " From POHdr " & _
                " Inner Join InvoicePOAdvanceDtl adv On adv.POID = POHdr.pRowID " & _
                " Inner Join InvoiceHdr InvHdr On InvHdr.pRowID = adv.InvoiceHdrID " & _
                " Where InvHdr.pRowID = '" & strInvoiceID & "' And POHdr.advPayment_Status = 2 "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Delete InvoicePOAdvanceDtl - By Mohit on 09 Oct 2015 -------
        If intCanDelete >= 0 Then
            strQry = " Delete InvoicePOAdvanceDtl Where InvoiceHdrID = '" & strInvoiceID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Invoice PO Item Detail -------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From InvoicePODtl Where InvHdrID = '" & strInvoiceID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Invoice Packing Detail -------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From InvoicePack Where InvHdrID = '" & strInvoiceID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- U D Ps -----------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteUDPs("66", strInvoiceID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Comments ---------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteComment("66", strInvoiceID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Enclosures -------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteEnclosures("66", strInvoiceID), -1, 0)
        End If
        ' ---------------------------------------------------------------

        ' -- Invoice Header ---------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete from InvoiceHdr where pRowID = '" & strInvoiceID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Invoice"
        End If

        CommonFxn.ExecuteQuery("Commit Tran")
        Return ""
    End Function

    Function UpdatePOAdvanceOnInvoiceDelete(ByVal InvoiceHdrID As String) As Boolean
        Dim sQry = "Select Distinct POItemHdr.POID " & _
            " From InvoiceHdr Inv " & _
            " Inner Join InvoicePODtl InvDtl On InvDtl.InvHdrID = Inv.pRowID " & _
            " Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID " & _
            " Where Inv.pRowID = '" & InvoiceHdrID & "'"
    End Function

    ' --- To Delete Invoices Details From Production Module Done By Amit Tiwari On 14-Mar-2015 Start ----------------
    Public Function RemoveNewInvoice(ByVal strInvoiceID As String) As String
        Dim ds As DataSet
        Dim dtDetail As DataTable
        Dim intCanDelete As Int16
        intCanDelete = 0
        Dim AssoType As String = ""
        strQry = " Select Status,Isnull(OrderType,'') As OrderType, ISNULL(InvoiceNo,'') As InvoiceNo From VPOInvoiceHdr where pRowID = '" & Trim(strInvoiceID) & "'"
        strQry &= "          " & Chr(253) & "            "
        strQry &= " Select Isnull(VPOItemDtlID,'') As VPOItemDtlID,Isnull(VPOItemProcessID,'') As VPOItemProcessID,Isnull(VPOHDRID,'') As VPOID from VPOInvoicePODtl where InvoiceHdrID = '" & Trim(strInvoiceID) & "'"
        ds = CommonFxn.GetData(strQry)
        dtDetail = ds.Tables(1)
        AssoType = ds.Tables(0).Rows(0).Item("OrderType")
        If ds.Tables(0).Rows(0).Item("Status") = "65" Then
            Return "The work has already Closed! Cannot Delete Invoice"
        Else
            intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        End If

        ''--------------- Delete Invoice Taxes ------------------------''
        If intCanDelete >= 0 Then
            strQry = "Delete from VPOInvoiceTaxDtl where InvoiceHdrID= '" & Trim(strInvoiceID) & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strInvoiceID, "Deletion, Identifier = InvoiceHdrId, InvoiceNo = " & ds.Tables(0).Rows(0).Item("InvoiceNo"), "VPOInvoiceTaxDtl")
        End If
        ''---------------------------------------------------------------------''

        ''---------------Delete Invoice PO Details------------------------''
        If intCanDelete >= 0 Then
            strQry = "Delete from VPOInvoicePODtl where InvoiceHdrID = '" & Trim(strInvoiceID) & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strInvoiceID, "Deletion, Identifier = InvoiceHdrId, InvoiceNo = " & ds.Tables(0).Rows(0).Item("InvoiceNo"), "VPOInvoicePODtl")
        End If
        ''---------------------------------------------------------------------''

        ''---------------Delete Invoice Header Details ------------------------''
        If intCanDelete >= 0 Then
            strQry = "Delete from VpoInvoiceHdr where pRowID = '" & Trim(strInvoiceID) & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strInvoiceID, "Deletion, Identifier = pRowID, InvoiceNo = " & ds.Tables(0).Rows(0).Item("InvoiceNo"), "VpoInvoiceHdr")
        End If
        ''---------------------------------------------------------------------''
        If AssoType = "01" Or AssoType = "11" Or AssoType = "31" Or AssoType = "36" Then
            For U = 0 To dtDetail.Rows.Count - 1
                If Not SetShippedVPOQty(Trim(dtDetail.Rows(U).Item("VPOItemDtlID")), AssoType, Trim(dtDetail.Rows(U).Item("VPOItemProcessID"))) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Return "Could not Delete "
                End If
            Next
        End If
        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete "
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Private Function SetShippedVPOQty(ByVal sVPOItemID As String, ByVal sOrderType As String, Optional ByVal sProcess_ID As String = "") As Boolean
        Dim sQuery As String = ""
        If sOrderType = "01" Then
            sQuery = "Update VPOItemDtl Set ShippedQty= "
            sQuery &= "("
            sQuery &= "Select Sum(Isnull(InvoiceQty,0)) from VPOInvoicePODtl Dtl "
            sQuery &= "Inner Join VPOInvoiceHdr Hdr on Hdr.pRowID=Dtl.InvoiceHdrID "
            sQuery &= "Where Dtl.recEnable=1 And Hdr.recEnable=1 And Hdr.OrderType='" & sOrderType & "' And Isnull(Dtl.VPOItemDTLID,'')='" & sVPOItemID & "' "
            sQuery &= ") "
            sQuery &= "Where pRowID='" & Trim(sVPOItemID) & "'"
        ElseIf sOrderType = "11" Then
            sQuery = "Update VPOItemProcess Set ShippedQty= "
            sQuery &= "("
            sQuery &= "Select Sum(Isnull(InvoiceQty,0)) from VPOInvoicePODtl Dtl "
            sQuery &= "Inner Join VPOInvoiceHdr Hdr on Hdr.pRowID=Dtl.InvoiceHdrID "
            sQuery &= "Where Dtl.recEnable=1 And Hdr.recEnable=1 And Hdr.OrderType='" & sOrderType & "' And Isnull(Dtl.VPOItemDTLID,'')='" & sVPOItemID & "'  And Isnull(Dtl.VPOItemProcessID,'')='" & sProcess_ID & "' "
            sQuery &= ") "
            sQuery &= "Where pRowID='" & Trim(sProcess_ID) & "' And VPOItemDTLID='" & Trim(sVPOItemID) & "' "
        Else
            sQuery = "Update VPOOutputMaterialDtl Set ShippedQty= "
            sQuery &= "("
            sQuery &= "Select Sum(Isnull(InvoiceQty,0)) from VPOInvoicePODtl Dtl "
            sQuery &= "Inner Join VPOInvoiceHdr Hdr on Hdr.pRowID=Dtl.InvoiceHdrID "
            sQuery &= "Where Dtl.recEnable=1 And Hdr.recEnable=1 And Hdr.OrderType='" & sOrderType & "' And Isnull(Dtl.VPOItemDTLID,'')='" & sVPOItemID & "' And Isnull(Dtl.VPOItemProcessID,'')='" & sProcess_ID & "' "
            sQuery &= ") "
            sQuery &= "Where pRowID='" & Trim(sProcess_ID) & "' And VPOMRPRefID='" & Trim(sVPOItemID) & "' "
        End If
        If CommonFxn.ExecuteQuery(sQuery, sVPOItemID, "Updation", "VPOItemDtl") < 0 Then
            Return False
        End If
        Return True
    End Function
    ' --- To Delete Invoices Details From Production Module Done By Amit Tiwari On 14-Mar-2015 End ----------------

    Public Function UpdateShipValue(ByVal strConTextID As String, ByVal Mode As Int16) As Boolean

        strQry = "Exec [sp_UpdatePOShipValue] @ContextID = '" & strConTextID & "', @Mode = " & Mode & " "
        CommonFxn.GetData(strQry)
        Return True


        ' ====== Update Shipping Information for PO Item Header ===========================================
        strQry = "Update POItemHdr Set ShippedQty = ISNULL(POItemHdrShip.ShippedQty, 0), " & _
            " ShippedValue = ISNULL(POItemHdrShip.ShippedValue, 0), ShipDt = POItemHdrShip.ShipDate " & _
                " From POItemHdr  " & _
                " Left Join POItemHdrShip on POItemHdrShip.pRowID = POItemHdr.pRowID "
        If Mode > 0 Then
            strQry &= " Inner Join InvoicePODtl iDtl ON iDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join InvoiceHdr iHdr ON iHdr.pRowID = iDtl.InvHdrID "
        End If
        If Mode > 2 Then
            strQry &= " Inner Join VesselAWBDtl iAwb ON iAwb.pRowID = iHdr.AWBNo " & _
                " Inner Join VesselHeader vsl ON vsl.pRowID = iAwb.VesselHdrID "
        End If
        strQry &= " Where 1 = 1"

        Select Case Mode
            Case 1      ' Invoice ID
                strQry &= " And iHdr.pRowID = '" & strConTextID & "' "
            Case 2      ' AWB ID
                strQry &= " And iHdr.AWBNo = '" & strConTextID & "' "
            Case 3      ' Vessel ID
                strQry &= " And vsl.pRowID = '" & strConTextID & "' "
            Case Else
                ' - Nothing -
        End Select
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' =================================================================================================

        ' ====== Update Shipping Information for PO Item Header Ship To Details ===========================
        strQry = "Update POItemHdrShipToDtl Set ShippedQty = ISNULL(POItemHdrShipToDtlShip.ShippedQty, 0), " & _
            " ShippedValue = ISNULL(POItemHdrShipToDtlShip.ShippedValue, 0), " & _
            " ShipDt = POItemHdrShipToDtlShip.ShipDate " & _
            " From POItemHdrShipToDtl " & _
            " Left Join POItemHdrShipToDtlShip on POItemHdrShipToDtlShip.POItemHdrShipToDtlRowID = POItemHdrShipToDtl.pRowID "
        If Mode > 0 Then
            strQry &= " Inner Join InvoicePODtl iDtl ON iDtl.POItemHdrID = POItemHdrShipToDtl.POItemHdrID " & _
                " Inner Join InvoiceHdr iHdr ON iHdr.pRowID = iDtl.InvHdrID And iHdr.ShipTo = POItemHdrShipToDtl.ShipToID "
        End If
        If Mode > 2 Then
            strQry &= " Inner Join VesselAWBDtl iAwb ON iAwb.pRowID = iHdr.AWBNo " & _
                " Inner Join VesselHeader vsl ON vsl.pRowID = iAwb.VesselHdrID "
        End If
        strQry &= " Where 1 = 1"

        Select Case Mode
            Case 1      ' Invoice ID
                strQry &= " And iHdr.pRowID = '" & strConTextID & "' "
            Case 2      ' AWB ID
                strQry &= " And iHdr.AWBNo = '" & strConTextID & "' "
            Case 3      ' Vessel ID
                strQry &= " And vsl.pRowID = '" & strConTextID & "' "
            Case Else
                ' - Nothing -
        End Select
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' =================================================================================================

        Return True
    End Function
    Public Function IsAssoPackingDone(ByVal strInvID As String) As Boolean

        '' -- Load Invoice PO Item Details ----------------------------------------
        strQry = " Select InvItem.pRowID As InvPOItemDtlID, ISNULL(VendorInvPOSizeDtl.pRowID,'') As InvoicePOSizeDtlRowID, " & _
            " ISNULL(VendorInvPOSizeDtl.ShippedQty,InvItem.ShippedQty) As InvoicedQty, " & _
            " " & _
            " ISNULL(POHdr.pRowID,'') as POID, ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
            " ISNULL(POHdr.IIPoNo,'') AS IIPoNo, POHdr.Status as POStatus, POItemHdr.Status as ItemStatus, POHdr.OrderType, " & _
            " POItemStatus = (Case When POItemHdr.Status > 0 Then POItemHdr.Status Else Convert(int,POHdr.status) End), " & _
            " ISNULL(gdPOLevel.MainDescr,'') As POLevelDescr," & _
            " ISNULL(POItemHdr.pRowID,'') As POItemHdrID, ISNULL(POItemHdr.ItemID,'') As ItemID, " & _
            " ISNULL(SetItem.ItemNo,'') As ItemNo, ISNULL(SetItem.ItemDescr,'') As ItemDescr, ISNULL(POItemHdr.ItemSet,'') As ItemSet, " & _
            " ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef,  ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef,  ISNULL(POItemHdr.UPCNo,'') As UPCNo, " & _
            " ISNULL(POItemHdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(POItemHdr.SizeGroupID,'') as SizeGroupID, " & _
            " ISNULL(POItemHdr.ColorID,'') as ColorID, ISNULL(GenColor.MainDescr,'') as Color, " & _
            " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, POItemHdr.InDCDate, POItemHdr.InStoreDate, " & _
            " ISNULL(VendorInvPOSizeDtl.SizeID,'') As SizeID, ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As SizeDescr, " & _
            " " & _
            " ISNULL((Select SUM(AnyPackDtl.QtyPerCarton*AnyPackHdr.NoofCarton) From VendorInvPack AnyPackHdr " & _
            "           Inner Join VendorInvPackPOItemDtl AnyPackDtl on AnyPackDtl.InvPackHdrID = AnyPackHdr.pRowID " & _
            "               And AnyPackDtl.InvPOItemDtlID = InvItem.pRowID And ISNULL(AnyPackDtl.InvPOSizeDtlID,'') = ISNULL(VendorInvPOSizeDtl.pRowID,'') " & _
            "           Where AnyPackHdr.InvHdrID = InvItem.InvHdrID),0) As PackedTD " & _
            " " & _
            " From VendorInvPODtl InvItem " & _
            " Inner Join VendorInvHdr On VendorInvHdr.pRowID = InvItem.InvHdrID " & _
            " Inner Join POItemHdr On POItemHdr.pRowID = InvItem.POItemHdrID " & _
            " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
            " Left Join ItemMst SetItem On SetItem.pRowID = POItemHdr.ItemID " & _
            " Left join GenMst GenColor On GenColor.pGenRowID = POItemHdr.ColorID and GenColor.GenID = '010' " & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = POHdr.POLevelID " & _
            " " & _
            " Left Join VendorInvPOSizeDtl On VendorInvPOSizeDtl.InvPODtlID = InvItem.pRowID " & _
            " Left join GenSizeGroupMst On GenSizeGroupMst.pRowID = VendorInvPOSizeDtl.SizeID " & _
            " " & _
            " Where InvItem.InvHdrID = '" & strInvID & "' "

        strQry = " Select t.InvPOItemDtlID, t.InvoicePOSizeDtlRowID, t.InvoicedQty, " & _
            " t.POID, t.BuyerPONo, t.IIPoNo, t.POStatus, t.ItemStatus, t.OrderType, t.POItemStatus, t.POLevelDescr," & _
            " t.POItemHdrID, t.ItemID, t.ItemNo, t.ItemDescr, t.ItemSet, " & _
            " t.CustomerItemRef,  t.VendorItemRef, t.UPCNo, t.CustomerItemDescr, t.SizeGroupID, " & _
            " t.DeliveryDt, t.ConfirmDelDt, t.ExFactory, t.ExtendedDt, t.InDCDate, t.InStoreDate, " & _
            " t.ColorID, t.Color, t.SizeID, t.SizeDescr, t.PackedTD " & _
            " From (" & strQry & ") t " & _
            " Where t.InvoicedQty > t.PackedTD " & _
            " Order by t.InvPOItemDtlID, t.InvoicePOSizeDtlRowID "

        ds = CommonFxn.GetData(strQry)
        Return ds.Tables(0).Rows.Count > 0
        ''-------------------------------------------------------------------------
    End Function
    Public Function IsPackingDone(ByVal strInvID As String) As Boolean

        '' -- Load Invoice PO Item Details ----------------------------------------
        strQry = " Select InvItem.pRowID As InvPOItemDtlID, ISNULL(InvoicePOSizeDtl.pRowID,'') As InvoicePOSizeDtlRowID, " & _
            " ISNULL(InvoicePOSizeDtl.ShippedQty,InvItem.ShippedQty) As InvoicedQty, " & _
            " " & _
            " ISNULL(POHdr.pRowID,'') as POID, ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
            " ISNULL(POHdr.IIPoNo,'') AS IIPoNo, POHdr.Status as POStatus, POItemHdr.Status as ItemStatus, POHdr.OrderType, " & _
            " POItemStatus = (Case When POItemHdr.Status > 0 Then POItemHdr.Status Else Convert(int,POHdr.status) End), " & _
            " ISNULL(gdPOLevel.MainDescr,'') As POLevelDescr," & _
            " ISNULL(POItemHdr.pRowID,'') As POItemHdrID, ISNULL(POItemHdr.ItemID,'') As ItemID, " & _
            " ISNULL(SetItem.ItemNo,'') As ItemNo, ISNULL(SetItem.ItemDescr,'') As ItemDescr, ISNULL(POItemHdr.ItemSet,'') As ItemSet, " & _
            " ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef,  ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef,  ISNULL(POItemHdr.UPCNo,'') As UPCNo, " & _
            " ISNULL(POItemHdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(POItemHdr.SizeGroupID,'') as SizeGroupID, " & _
            " ISNULL(POItemHdr.ColorID,'') as ColorID, ISNULL(GenColor.MainDescr,'') as Color, " & _
            " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, POItemHdr.InDCDate, POItemHdr.InStoreDate, " & _
            " ISNULL(InvoicePOSizeDtl.SizeID,'') As SizeID, ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As SizeDescr, " & _
            " " & _
            " ISNULL((Select SUM(AnyPackDtl.QtyPerCarton*AnyPackHdr.NoofCarton) From InvoicePack AnyPackHdr " & _
            "           Inner Join InvoicePackPOItemDtl AnyPackDtl on AnyPackDtl.InvPackHdrID = AnyPackHdr.pRowID " & _
            "               And AnyPackDtl.InvPOItemDtlID = InvItem.pRowID And ISNULL(AnyPackDtl.InvPOSizeDtlID,'') = ISNULL(InvoicePOSizeDtl.pRowID,'') " & _
            "           Where AnyPackHdr.InvHdrID = InvItem.InvHdrID),0) As PackedTD " & _
            " " & _
            " From InvoicePODtl InvItem " & _
            " Inner Join InvoiceHdr On InvoiceHdr.pRowID = InvItem.InvHdrID " & _
            " Inner Join POItemHdr On POItemHdr.pRowID = InvItem.POItemHdrID " & _
            " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
            " Left Join ItemMst SetItem On SetItem.pRowID = POItemHdr.ItemID " & _
            " Left join GenMst GenColor On GenColor.pGenRowID = POItemHdr.ColorID and GenColor.GenID = '010' " & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = POHdr.POLevelID " & _
            " " & _
            " Left Join InvoicePOSizeDtl On InvoicePOSizeDtl.InvPODtlID = InvItem.pRowID " & _
            " Left join GenSizeGroupMst On GenSizeGroupMst.pRowID = InvoicePOSizeDtl.SizeID " & _
            " " & _
            " Where InvItem.InvHdrID = '" & strInvID & "' "

        strQry = " Select t.InvPOItemDtlID, t.InvoicePOSizeDtlRowID, t.InvoicedQty, " & _
            " t.POID, t.BuyerPONo, t.IIPoNo, t.POStatus, t.ItemStatus, t.OrderType, t.POItemStatus, t.POLevelDescr," & _
            " t.POItemHdrID, t.ItemID, t.ItemNo, t.ItemDescr, t.ItemSet, " & _
            " t.CustomerItemRef,  t.VendorItemRef, t.UPCNo, t.CustomerItemDescr, t.SizeGroupID, " & _
            " t.DeliveryDt, t.ConfirmDelDt, t.ExFactory, t.ExtendedDt, t.InDCDate, t.InStoreDate, " & _
            " t.ColorID, t.Color, t.SizeID, t.SizeDescr, t.PackedTD " & _
            " From (" & strQry & ") t " & _
            " Where t.InvoicedQty > t.PackedTD " & _
            " Order by t.InvPOItemDtlID, t.InvoicePOSizeDtlRowID "

        ds = CommonFxn.GetData(strQry)
        Return ds.Tables(0).Rows.Count > 0
        ''-------------------------------------------------------------------------
    End Function
#Region "Asso Invoice Calculations"
    Public Function RecalculateAssoInvValues(ByVal strInvoiceID As String) As Boolean
        Dim intLoop As Integer
        Dim dblItemvFOBValueINR, dblValueComponentRatio, dblDBKAmount, dblDBKAmount1, dblDBKAmount2 As Double

        ' ======= Load Values =====================================================================================
        ' --- Load Invoice Item Details --------------------------------------
        If Trim(CommonFxn.SystemValues.Item("ClientCode")) = "C006" Then
            strQry = " Select ISNULL(Sum(NetValue),0) As GoodsValue " & _
                " From VendorInvPODtl Where InvHdrID = '" & strInvoiceID & "' "
        Else
            strQry = " Select ISNULL(Sum(ShippedQty * ISNULL(AvgPrice,NetPrice)),0) As GoodsValue " & _
                " From VendorInvPODtl Where InvHdrID = '" & strInvoiceID & "' "
        End If

        ' --------------------------------------------------------------------
        ' --- Load Invoice Header Values -------------------------------------
        strQry &= "           " & Chr(253) & "            " & _
            " Select ConRateINR, DBKApplicable, DBKAmount, " & _
            " vGoodsValue, vInvoiceValue, vFOBValue, " & _
            " vFreight, vInsurance, vDuty, vForwarding, vCommission, vDiscount, vOtherDdn, vHandlingCharges, vAdditionalCharges, " & _
            " vGoodsValueINR, vInvoiceValueINR, vFOBValueINR, " & _
            " vFreightINR, vInsuranceINR, vDutyINR, vForwardingINR, vCommissionINR, vDiscountINR, vOtherDdnINR, vHandlingChargesINR, vAdditionalChargesINR," & _
            " InvFreight, InvInsurance, InvDuty, InvForwarding, InvCommission, InvDiscount, InvOtherDdn, InvHandlingCharges, InvAdditionalCharges," & _
            " FOBFreight, FOBInsurance, FOBDuty, FOBForwarding, FOBCommission, FOBDiscount, FOBOtherDdn, FOBHandlingCharges, FOBAdditionalCharges " & _
            " From VendorInvHdr Where pRowID = '" & strInvoiceID & "' "
        ' ---------------------------------------------------------------------
        ' --- Load Invoice Item Set Details - DBK ----------------------------
        strQry &= "           " & Chr(253) & "            " & _
            " Select NetWt = itm.Weight * (Case itm.WeightUnit When 1 Then 0.453 Else 1 End), " & _
            " ISNULL(InvItem.ShippedQty * POItemDtl.QtySet,0) As InvoiceQty, ISNULL(POItemDtl.ItemPrice,0) As ItemPrice, " & _
            " ISNULL(gdDBK.numVal1,0) As DBKPage, ISNULL(gdDBK.numVal2,0) As DBKRate " & _
            " From VendorInvPODtl InvItem " & _
            " Inner Join POItemHdr On POItemHdr.pRowID = InvItem.POItemHdrID " & _
            " Inner Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            " Inner Join ItemMst itm On itm.pRowID = POItemDtl.ItemID " & _
            " Left join GenMst gdDBK On gdDBK.pGenRowID = POItemDtl.DBKCommodityID " & _
            " Where InvItem.InvHdrID = '" & strInvoiceID & "' "
        ' --------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Or ds.Tables(1).Rows.Count < 1 Then Return True
        ' =========================================================================================================

        ' --- Compute Invoice Values -----------------------------------------
        ds.Tables(1).Rows(0).Item("vGoodsValue") = ds.Tables(0).Rows(0).Item("GoodsValue")
        ds.Tables(1).Rows(0).Item("vGoodsValueINR") = ds.Tables(1).Rows(0).Item("vGoodsValue") * ds.Tables(1).Rows(0).Item("ConRateINR")

        ds.Tables(1).Rows(0).Item("vInvoiceValue") = ds.Tables(1).Rows(0).Item("vGoodsValue") _
            + IIf(ds.Tables(1).Rows(0).Item("InvFreight") = 2, 0 - ds.Tables(1).Rows(0).Item("vFreight"), IIf(ds.Tables(1).Rows(0).Item("InvFreight") = 1, ds.Tables(1).Rows(0).Item("vFreight"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvInsurance") = 2, 0 - ds.Tables(1).Rows(0).Item("vInsurance"), IIf(ds.Tables(1).Rows(0).Item("InvInsurance") = 1, ds.Tables(1).Rows(0).Item("vInsurance"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvDuty") = 2, 0 - ds.Tables(1).Rows(0).Item("vDuty"), IIf(ds.Tables(1).Rows(0).Item("InvDuty") = 1, ds.Tables(1).Rows(0).Item("vDuty"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvForwarding") = 2, 0 - ds.Tables(1).Rows(0).Item("vForwarding"), IIf(ds.Tables(1).Rows(0).Item("InvForwarding") = 1, ds.Tables(1).Rows(0).Item("vForwarding"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvCommission") = 2, 0 - ds.Tables(1).Rows(0).Item("vCommission"), IIf(ds.Tables(1).Rows(0).Item("InvCommission") = 1, ds.Tables(1).Rows(0).Item("vCommission"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvDiscount") = 2, 0 - ds.Tables(1).Rows(0).Item("vDiscount"), IIf(ds.Tables(1).Rows(0).Item("InvDiscount") = 1, ds.Tables(1).Rows(0).Item("vDiscount"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvOtherDdn") = 2, 0 - ds.Tables(1).Rows(0).Item("vOtherDdn"), IIf(ds.Tables(1).Rows(0).Item("InvOtherDdn") = 1, ds.Tables(1).Rows(0).Item("vOtherDdn"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvHandlingCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vHandlingCharges"), IIf(ds.Tables(1).Rows(0).Item("InvHandlingCharges") = 1, ds.Tables(1).Rows(0).Item("vHandlingCharges"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvAdditionalCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vAdditionalCharges"), IIf(ds.Tables(1).Rows(0).Item("InvAdditionalCharges") = 1, ds.Tables(1).Rows(0).Item("vAdditionalCharges"), 0))

        ds.Tables(1).Rows(0).Item("vInvoiceValueINR") = ds.Tables(1).Rows(0).Item("vGoodsValueINR") _
            + IIf(ds.Tables(1).Rows(0).Item("InvFreight") = 2, 0 - ds.Tables(1).Rows(0).Item("vFreightINR"), IIf(ds.Tables(1).Rows(0).Item("InvFreight") = 1, ds.Tables(1).Rows(0).Item("vFreightINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvInsurance") = 2, 0 - ds.Tables(1).Rows(0).Item("vInsuranceINR"), IIf(ds.Tables(1).Rows(0).Item("InvInsurance") = 1, ds.Tables(1).Rows(0).Item("vInsuranceINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvDuty") = 2, 0 - ds.Tables(1).Rows(0).Item("vDutyINR"), IIf(ds.Tables(1).Rows(0).Item("InvDuty") = 1, ds.Tables(1).Rows(0).Item("vDutyINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvForwarding") = 2, 0 - ds.Tables(1).Rows(0).Item("vForwardingINR"), IIf(ds.Tables(1).Rows(0).Item("InvForwarding") = 1, ds.Tables(1).Rows(0).Item("vForwardingINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvCommission") = 2, 0 - ds.Tables(1).Rows(0).Item("vCommissionINR"), IIf(ds.Tables(1).Rows(0).Item("InvCommission") = 1, ds.Tables(1).Rows(0).Item("vCommissionINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvDiscount") = 2, 0 - ds.Tables(1).Rows(0).Item("vDiscountINR"), IIf(ds.Tables(1).Rows(0).Item("InvDiscount") = 1, ds.Tables(1).Rows(0).Item("vDiscountINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvOtherDdn") = 2, 0 - ds.Tables(1).Rows(0).Item("vOtherDdnINR"), IIf(ds.Tables(1).Rows(0).Item("InvOtherDdn") = 1, ds.Tables(1).Rows(0).Item("vOtherDdnINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvHandlingCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vHandlingChargesINR"), IIf(ds.Tables(1).Rows(0).Item("InvHandlingCharges") = 1, ds.Tables(1).Rows(0).Item("vHandlingChargesINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvAdditionalCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vAdditionalChargesINR"), IIf(ds.Tables(1).Rows(0).Item("InvAdditionalCharges") = 1, ds.Tables(1).Rows(0).Item("vAdditionalChargesINR"), 0))

        ds.Tables(1).Rows(0).Item("vFOBValue") = ds.Tables(1).Rows(0).Item("vGoodsValue") _
            + IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 2, 0 - ds.Tables(1).Rows(0).Item("vFreight"), IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 1, ds.Tables(1).Rows(0).Item("vFreight"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 2, 0 - ds.Tables(1).Rows(0).Item("vInsurance"), IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 1, ds.Tables(1).Rows(0).Item("vInsurance"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 2, 0 - ds.Tables(1).Rows(0).Item("vDuty"), IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 1, ds.Tables(1).Rows(0).Item("vDuty"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 2, 0 - ds.Tables(1).Rows(0).Item("vForwarding"), IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 1, ds.Tables(1).Rows(0).Item("vForwarding"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 2, 0 - ds.Tables(1).Rows(0).Item("vCommission"), IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 1, ds.Tables(1).Rows(0).Item("vCommission"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 2, 0 - ds.Tables(1).Rows(0).Item("vDiscount"), IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 1, ds.Tables(1).Rows(0).Item("vDiscount"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 2, 0 - ds.Tables(1).Rows(0).Item("vOtherDdn"), IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 1, ds.Tables(1).Rows(0).Item("vOtherDdn"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vHandlingCharges"), IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 1, ds.Tables(1).Rows(0).Item("vHandlingCharges"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vAdditionalCharges"), IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 1, ds.Tables(1).Rows(0).Item("vAdditionalCharges"), 0))

        ds.Tables(1).Rows(0).Item("vFOBValueINR") = ds.Tables(1).Rows(0).Item("vGoodsValueINR") _
            + IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 2, 0 - ds.Tables(1).Rows(0).Item("vFreightINR"), IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 1, ds.Tables(1).Rows(0).Item("vFreightINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 2, 0 - ds.Tables(1).Rows(0).Item("vInsuranceINR"), IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 1, ds.Tables(1).Rows(0).Item("vInsuranceINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 2, 0 - ds.Tables(1).Rows(0).Item("vDutyINR"), IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 1, ds.Tables(1).Rows(0).Item("vDutyINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 2, 0 - ds.Tables(1).Rows(0).Item("vForwardingINR"), IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 1, ds.Tables(1).Rows(0).Item("vForwardingINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 2, 0 - ds.Tables(1).Rows(0).Item("vCommissionINR"), IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 1, ds.Tables(1).Rows(0).Item("vCommissionINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 2, 0 - ds.Tables(1).Rows(0).Item("vDiscountINR"), IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 1, ds.Tables(1).Rows(0).Item("vDiscountINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 2, 0 - ds.Tables(1).Rows(0).Item("vOtherDdnINR"), IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 1, ds.Tables(1).Rows(0).Item("vOtherDdnINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vHandlingChargesINR"), IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 1, ds.Tables(1).Rows(0).Item("vHandlingChargesINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vAdditionalChargesINR"), IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 1, ds.Tables(1).Rows(0).Item("vAdditionalChargesINR"), 0))
        ' --------------------------------------------------------------------

        ' --- Calculate Component Ratio --------------------------------------
        ' dblValueComponentRatio = GetInvoiceComponentValues(strInvoiceID)
        dblValueComponentRatio = IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 2, 0 - ds.Tables(1).Rows(0).Item("vFreight"), IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 1, ds.Tables(1).Rows(0).Item("vFreight"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 2, 0 - ds.Tables(1).Rows(0).Item("vInsurance"), IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 1, ds.Tables(1).Rows(0).Item("vInsurance"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 2, 0 - ds.Tables(1).Rows(0).Item("vDuty"), IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 1, ds.Tables(1).Rows(0).Item("vDuty"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 2, 0 - ds.Tables(1).Rows(0).Item("vForwarding"), IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 1, ds.Tables(1).Rows(0).Item("vForwarding"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 2, 0 - ds.Tables(1).Rows(0).Item("vCommission"), IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 1, ds.Tables(1).Rows(0).Item("vCommission"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 2, 0 - ds.Tables(1).Rows(0).Item("vDiscount"), IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 1, ds.Tables(1).Rows(0).Item("vDiscount"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 2, 0 - ds.Tables(1).Rows(0).Item("vOtherDdn"), IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 1, ds.Tables(1).Rows(0).Item("vOtherDdn"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vHandlingCharges"), IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 1, ds.Tables(1).Rows(0).Item("vHandlingCharges"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vAdditionalCharges"), IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 1, ds.Tables(1).Rows(0).Item("vAdditionalCharges"), 0))

        dblValueComponentRatio = 0
        If ds.Tables(1).Rows(0).Item("vFOBValue") > 0 Then dblValueComponentRatio /= ds.Tables(1).Rows(0).Item("vFOBValue")
        ' --------------------------------------------------------------------

        ' --- Calculate DBK Amount -------------------------------------------
        If ds.Tables(2).Rows.Count > 0 Then
            If ds.Tables(1).Rows(0).Item("DBKApplicable") = 1 Then
                dblDBKAmount = 0 : dblDBKAmount1 = 0 : dblDBKAmount2 = 0
                For intLoop = 0 To ds.Tables(2).Rows.Count - 1
                    dblItemvFOBValueINR = ds.Tables(2).Rows(intLoop).Item("ItemPrice") * ds.Tables(2).Rows(intLoop).Item("InvoiceQty") * ds.Tables(1).Rows(0).Item("ConRateINR")
                    dblItemvFOBValueINR = dblItemvFOBValueINR * (1 + dblValueComponentRatio)
                    dblDBKAmount1 = dblItemvFOBValueINR * ds.Tables(2).Rows(intLoop).Item("DBKPage") / 100

                    dblDBKAmount2 = ds.Tables(2).Rows(intLoop).Item("NetWt") * ds.Tables(2).Rows(intLoop).Item("InvoiceQty") _
                        * ds.Tables(2).Rows(intLoop).Item("DBKRate") / 1000
                    If dblDBKAmount2 <= 0 Then dblDBKAmount2 = dblDBKAmount1
                    dblDBKAmount += System.Math.Round(System.Math.Min(dblDBKAmount1, dblDBKAmount2), 2)
                Next
                ds.Tables(1).Rows(0).Item("DBKAmount") = dblDBKAmount
            Else
                ds.Tables(1).Rows(0).Item("DBKAmount") = 0
            End If
        End If
        ' --------------------------------------------------------------------

        ' --- Update Invoice Values ------------------------------------------
        strQry = "Update VendorInvHdr set " & _
            " vGoodsValue = " & ds.Tables(1).Rows(0).Item("vGoodsValue") & ", " & _
            " vGoodsValueINR = " & ds.Tables(1).Rows(0).Item("vGoodsValueINR") & ", " & _
            " vInvoiceValue = " & ds.Tables(1).Rows(0).Item("vInvoiceValue") & ", " & _
            " vInvoiceValueINR = " & ds.Tables(1).Rows(0).Item("vInvoiceValueINR") & ", " & _
            " vFOBValue = " & ds.Tables(1).Rows(0).Item("vFOBValue") & ", " & _
            " vFOBValueINR = " & ds.Tables(1).Rows(0).Item("vFOBValueINR") & ", " & _
            " DBKAmount = " & ds.Tables(1).Rows(0).Item("DBKAmount") & ", " & _
            " recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getDate() " & _
            " Where pRowID = '" & strInvoiceID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' --------------------------------------------------------------------

        ' --- Update Invoice Detail - Invoice & FOB Values -------------------
        strQry = " Update VendorInvPODtl Set " & _
            " /* Select iDtl.NetValue, iHdr.vGoodsValue, iHdr.vInvoiceValue, iHdr.vFOBValue, */ " & _
            " NetInvoiceValue = iDtl.NetValue * (Case When iHdr.vGoodsValue > 0 Then iHdr.vInvoiceValue / iHdr.vGoodsValue Else 1 End), " & _
            " NetFOBValue = iDtl.NetValue * (Case When iHdr.vGoodsValue > 0 Then iHdr.vFOBValue / iHdr.vGoodsValue Else 1 End) " & _
            " From VendorInvPODtl iDtl " & _
            " Inner Join VendorInvHdr iHdr on iHdr.pRowID = iDtl.InvHdrID " & _
            " Where iDtl.InvHdrID = '" & strInvoiceID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' --------------------------------------------------------------------
        Return True
    End Function
#End Region

#Region " Invoice Calculations "
    Public Function RecalculateInvoiceValues(ByVal strInvoiceID As String) As Boolean
        Dim intLoop As Integer
        Dim dblItemvFOBValueINR, dblValueComponentRatio, dblDBKAmount, dblDBKAmount1, dblDBKAmount2 As Double

        ' ======= Load Values =====================================================================================
        ' --- Load Invoice Item Details --------------------------------------
        If Trim(CommonFxn.SystemValues.Item("ClientCode")) = "C006" Then
            strQry = " Select ISNULL(Sum(NetValue),0) As GoodsValue " & _
                " From InvoicePODtl Where InvHdrID = '" & strInvoiceID & "' "
        Else
            strQry = " Select ISNULL(Sum(ShippedQty * ISNULL(AvgPrice,NetPrice)),0) As GoodsValue " & _
                " From InvoicePODtl Where InvHdrID = '" & strInvoiceID & "' "
        End If

        ' --------------------------------------------------------------------
        ' --- Load Invoice Header Values -------------------------------------
        strQry &= "           " & Chr(253) & "            " & _
            " Select ConRateINR, DBKApplicable, DBKAmount, " & _
            " vGoodsValue, vInvoiceValue, vFOBValue, " & _
            " vFreight, vInsurance, vDuty, vForwarding, vCommission, vDiscount, vOtherDdn, vHandlingCharges, vAdditionalCharges, vPOAdvances, " & _
            " vGoodsValueINR, vInvoiceValueINR, vFOBValueINR, " & _
            " vFreightINR, vInsuranceINR, vDutyINR, vForwardingINR, vCommissionINR, vDiscountINR, vOtherDdnINR, vHandlingChargesINR, vAdditionalChargesINR, vPOAdvancesINR, " & _
            " InvFreight, InvInsurance, InvDuty, InvForwarding, InvCommission, InvDiscount, InvOtherDdn, InvHandlingCharges, InvAdditionalCharges, InvPOAdvances, " & _
            " FOBFreight, FOBInsurance, FOBDuty, FOBForwarding, FOBCommission, FOBDiscount, FOBOtherDdn, FOBHandlingCharges, FOBAdditionalCharges, FOBPOAdvances " & _
            " From InvoiceHdr Where pRowID = '" & strInvoiceID & "' "
        ' ---------------------------------------------------------------------
        ' --- Load Invoice Item Set Details - DBK ----------------------------
        strQry &= "           " & Chr(253) & "            " & _
            " Select NetWt = itm.Weight * (Case itm.WeightUnit When 1 Then 0.453 Else 1 End), " & _
            " ISNULL(InvItem.ShippedQty * POItemDtl.QtySet,0) As InvoiceQty, ISNULL(POItemDtl.ItemPrice,0) As ItemPrice, " & _
            " ISNULL(gdDBK.numVal1,0) As DBKPage, ISNULL(gdDBK.numVal2,0) As DBKRate " & _
            " From InvoicePODtl InvItem " & _
            " Inner Join POItemHdr On POItemHdr.pRowID = InvItem.POItemHdrID " & _
            " Inner Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            " Inner Join ItemMst itm On itm.pRowID = POItemDtl.ItemID " & _
            " Left join GenMst gdDBK On gdDBK.pGenRowID = POItemDtl.DBKCommodityID " & _
            " Where InvItem.InvHdrID = '" & strInvoiceID & "' "
        ' --------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Or ds.Tables(1).Rows.Count < 1 Then Return True
        ' =========================================================================================================

        ' --- Compute Invoice Values -----------------------------------------
        ds.Tables(1).Rows(0).Item("vGoodsValue") = ds.Tables(0).Rows(0).Item("GoodsValue")
        ds.Tables(1).Rows(0).Item("vGoodsValueINR") = ds.Tables(1).Rows(0).Item("vGoodsValue") * ds.Tables(1).Rows(0).Item("ConRateINR")

        ds.Tables(1).Rows(0).Item("vInvoiceValue") = ds.Tables(1).Rows(0).Item("vGoodsValue") _
            + IIf(ds.Tables(1).Rows(0).Item("InvFreight") = 2, 0 - ds.Tables(1).Rows(0).Item("vFreight"), IIf(ds.Tables(1).Rows(0).Item("InvFreight") = 1, ds.Tables(1).Rows(0).Item("vFreight"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvInsurance") = 2, 0 - ds.Tables(1).Rows(0).Item("vInsurance"), IIf(ds.Tables(1).Rows(0).Item("InvInsurance") = 1, ds.Tables(1).Rows(0).Item("vInsurance"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvDuty") = 2, 0 - ds.Tables(1).Rows(0).Item("vDuty"), IIf(ds.Tables(1).Rows(0).Item("InvDuty") = 1, ds.Tables(1).Rows(0).Item("vDuty"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvForwarding") = 2, 0 - ds.Tables(1).Rows(0).Item("vForwarding"), IIf(ds.Tables(1).Rows(0).Item("InvForwarding") = 1, ds.Tables(1).Rows(0).Item("vForwarding"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvCommission") = 2, 0 - ds.Tables(1).Rows(0).Item("vCommission"), IIf(ds.Tables(1).Rows(0).Item("InvCommission") = 1, ds.Tables(1).Rows(0).Item("vCommission"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvDiscount") = 2, 0 - ds.Tables(1).Rows(0).Item("vDiscount"), IIf(ds.Tables(1).Rows(0).Item("InvDiscount") = 1, ds.Tables(1).Rows(0).Item("vDiscount"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvOtherDdn") = 2, 0 - ds.Tables(1).Rows(0).Item("vOtherDdn"), IIf(ds.Tables(1).Rows(0).Item("InvOtherDdn") = 1, ds.Tables(1).Rows(0).Item("vOtherDdn"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvHandlingCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vHandlingCharges"), IIf(ds.Tables(1).Rows(0).Item("InvHandlingCharges") = 1, ds.Tables(1).Rows(0).Item("vHandlingCharges"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvAdditionalCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vAdditionalCharges"), IIf(ds.Tables(1).Rows(0).Item("InvAdditionalCharges") = 1, ds.Tables(1).Rows(0).Item("vAdditionalCharges"), 0)) _
        + IIf(ds.Tables(1).Rows(0).Item("InvPOAdvances") = 2, 0 - ds.Tables(1).Rows(0).Item("vPOAdvances"), IIf(ds.Tables(1).Rows(0).Item("InvPOAdvances") = 1, ds.Tables(1).Rows(0).Item("vPOAdvances"), 0))

        ds.Tables(1).Rows(0).Item("vInvoiceValueINR") = ds.Tables(1).Rows(0).Item("vGoodsValueINR") _
            + IIf(ds.Tables(1).Rows(0).Item("InvFreight") = 2, 0 - ds.Tables(1).Rows(0).Item("vFreightINR"), IIf(ds.Tables(1).Rows(0).Item("InvFreight") = 1, ds.Tables(1).Rows(0).Item("vFreightINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvInsurance") = 2, 0 - ds.Tables(1).Rows(0).Item("vInsuranceINR"), IIf(ds.Tables(1).Rows(0).Item("InvInsurance") = 1, ds.Tables(1).Rows(0).Item("vInsuranceINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvDuty") = 2, 0 - ds.Tables(1).Rows(0).Item("vDutyINR"), IIf(ds.Tables(1).Rows(0).Item("InvDuty") = 1, ds.Tables(1).Rows(0).Item("vDutyINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvForwarding") = 2, 0 - ds.Tables(1).Rows(0).Item("vForwardingINR"), IIf(ds.Tables(1).Rows(0).Item("InvForwarding") = 1, ds.Tables(1).Rows(0).Item("vForwardingINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvCommission") = 2, 0 - ds.Tables(1).Rows(0).Item("vCommissionINR"), IIf(ds.Tables(1).Rows(0).Item("InvCommission") = 1, ds.Tables(1).Rows(0).Item("vCommissionINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvDiscount") = 2, 0 - ds.Tables(1).Rows(0).Item("vDiscountINR"), IIf(ds.Tables(1).Rows(0).Item("InvDiscount") = 1, ds.Tables(1).Rows(0).Item("vDiscountINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvOtherDdn") = 2, 0 - ds.Tables(1).Rows(0).Item("vOtherDdnINR"), IIf(ds.Tables(1).Rows(0).Item("InvOtherDdn") = 1, ds.Tables(1).Rows(0).Item("vOtherDdnINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvHandlingCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vHandlingChargesINR"), IIf(ds.Tables(1).Rows(0).Item("InvHandlingCharges") = 1, ds.Tables(1).Rows(0).Item("vHandlingChargesINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("InvAdditionalCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vAdditionalChargesINR"), IIf(ds.Tables(1).Rows(0).Item("InvAdditionalCharges") = 1, ds.Tables(1).Rows(0).Item("vAdditionalChargesINR"), 0)) _
        + IIf(ds.Tables(1).Rows(0).Item("InvPOAdvances") = 2, 0 - ds.Tables(1).Rows(0).Item("vPOAdvancesINR"), IIf(ds.Tables(1).Rows(0).Item("InvPOAdvances") = 1, ds.Tables(1).Rows(0).Item("vPOAdvancesINR"), 0))

        ds.Tables(1).Rows(0).Item("vFOBValue") = ds.Tables(1).Rows(0).Item("vGoodsValue") _
            + IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 2, 0 - ds.Tables(1).Rows(0).Item("vFreight"), IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 1, ds.Tables(1).Rows(0).Item("vFreight"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 2, 0 - ds.Tables(1).Rows(0).Item("vInsurance"), IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 1, ds.Tables(1).Rows(0).Item("vInsurance"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 2, 0 - ds.Tables(1).Rows(0).Item("vDuty"), IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 1, ds.Tables(1).Rows(0).Item("vDuty"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 2, 0 - ds.Tables(1).Rows(0).Item("vForwarding"), IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 1, ds.Tables(1).Rows(0).Item("vForwarding"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 2, 0 - ds.Tables(1).Rows(0).Item("vCommission"), IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 1, ds.Tables(1).Rows(0).Item("vCommission"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 2, 0 - ds.Tables(1).Rows(0).Item("vDiscount"), IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 1, ds.Tables(1).Rows(0).Item("vDiscount"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 2, 0 - ds.Tables(1).Rows(0).Item("vOtherDdn"), IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 1, ds.Tables(1).Rows(0).Item("vOtherDdn"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vHandlingCharges"), IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 1, ds.Tables(1).Rows(0).Item("vHandlingCharges"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vAdditionalCharges"), IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 1, ds.Tables(1).Rows(0).Item("vAdditionalCharges"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBPOAdvances") = 2, 0 - ds.Tables(1).Rows(0).Item("vPOAdvances"), IIf(ds.Tables(1).Rows(0).Item("FOBPOAdvances") = 1, ds.Tables(1).Rows(0).Item("vPOAdvances"), 0))

        ds.Tables(1).Rows(0).Item("vFOBValueINR") = ds.Tables(1).Rows(0).Item("vGoodsValueINR") _
            + IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 2, 0 - ds.Tables(1).Rows(0).Item("vFreightINR"), IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 1, ds.Tables(1).Rows(0).Item("vFreightINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 2, 0 - ds.Tables(1).Rows(0).Item("vInsuranceINR"), IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 1, ds.Tables(1).Rows(0).Item("vInsuranceINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 2, 0 - ds.Tables(1).Rows(0).Item("vDutyINR"), IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 1, ds.Tables(1).Rows(0).Item("vDutyINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 2, 0 - ds.Tables(1).Rows(0).Item("vForwardingINR"), IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 1, ds.Tables(1).Rows(0).Item("vForwardingINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 2, 0 - ds.Tables(1).Rows(0).Item("vCommissionINR"), IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 1, ds.Tables(1).Rows(0).Item("vCommissionINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 2, 0 - ds.Tables(1).Rows(0).Item("vDiscountINR"), IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 1, ds.Tables(1).Rows(0).Item("vDiscountINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 2, 0 - ds.Tables(1).Rows(0).Item("vOtherDdnINR"), IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 1, ds.Tables(1).Rows(0).Item("vOtherDdnINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vHandlingChargesINR"), IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 1, ds.Tables(1).Rows(0).Item("vHandlingChargesINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vAdditionalChargesINR"), IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 1, ds.Tables(1).Rows(0).Item("vAdditionalChargesINR"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBPOAdvances") = 2, 0 - ds.Tables(1).Rows(0).Item("vPOAdvancesINR"), IIf(ds.Tables(1).Rows(0).Item("FOBPOAdvances") = 1, ds.Tables(1).Rows(0).Item("vPOAdvancesINR"), 0))
        ' --------------------------------------------------------------------

        ' --- Calculate Component Ratio --------------------------------------
        ' dblValueComponentRatio = GetInvoiceComponentValues(strInvoiceID)
        dblValueComponentRatio = IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 2, 0 - ds.Tables(1).Rows(0).Item("vFreight"), IIf(ds.Tables(1).Rows(0).Item("FOBFreight") = 1, ds.Tables(1).Rows(0).Item("vFreight"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 2, 0 - ds.Tables(1).Rows(0).Item("vInsurance"), IIf(ds.Tables(1).Rows(0).Item("FOBInsurance") = 1, ds.Tables(1).Rows(0).Item("vInsurance"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 2, 0 - ds.Tables(1).Rows(0).Item("vDuty"), IIf(ds.Tables(1).Rows(0).Item("FOBDuty") = 1, ds.Tables(1).Rows(0).Item("vDuty"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 2, 0 - ds.Tables(1).Rows(0).Item("vForwarding"), IIf(ds.Tables(1).Rows(0).Item("FOBForwarding") = 1, ds.Tables(1).Rows(0).Item("vForwarding"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 2, 0 - ds.Tables(1).Rows(0).Item("vCommission"), IIf(ds.Tables(1).Rows(0).Item("FOBCommission") = 1, ds.Tables(1).Rows(0).Item("vCommission"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 2, 0 - ds.Tables(1).Rows(0).Item("vDiscount"), IIf(ds.Tables(1).Rows(0).Item("FOBDiscount") = 1, ds.Tables(1).Rows(0).Item("vDiscount"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 2, 0 - ds.Tables(1).Rows(0).Item("vOtherDdn"), IIf(ds.Tables(1).Rows(0).Item("FOBOtherDdn") = 1, ds.Tables(1).Rows(0).Item("vOtherDdn"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vHandlingCharges"), IIf(ds.Tables(1).Rows(0).Item("FOBHandlingCharges") = 1, ds.Tables(1).Rows(0).Item("vHandlingCharges"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 2, 0 - ds.Tables(1).Rows(0).Item("vAdditionalCharges"), IIf(ds.Tables(1).Rows(0).Item("FOBAdditionalCharges") = 1, ds.Tables(1).Rows(0).Item("vAdditionalCharges"), 0)) _
            + IIf(ds.Tables(1).Rows(0).Item("FOBPOAdvances") = 2, 0 - ds.Tables(1).Rows(0).Item("vPOAdvances"), IIf(ds.Tables(1).Rows(0).Item("FOBPOAdvances") = 1, ds.Tables(1).Rows(0).Item("vPOAdvances"), 0))

        dblValueComponentRatio = 0
        If ds.Tables(1).Rows(0).Item("vFOBValue") > 0 Then dblValueComponentRatio /= ds.Tables(1).Rows(0).Item("vFOBValue")
        ' --------------------------------------------------------------------

        ' --- Calculate DBK Amount -------------------------------------------
        If ds.Tables(2).Rows.Count > 0 Then
            If ds.Tables(1).Rows(0).Item("DBKApplicable") = 1 Then
                dblDBKAmount = 0 : dblDBKAmount1 = 0 : dblDBKAmount2 = 0
                For intLoop = 0 To ds.Tables(2).Rows.Count - 1
                    dblItemvFOBValueINR = ds.Tables(2).Rows(intLoop).Item("ItemPrice") * ds.Tables(2).Rows(intLoop).Item("InvoiceQty") * ds.Tables(1).Rows(0).Item("ConRateINR")
                    dblItemvFOBValueINR = dblItemvFOBValueINR * (1 + dblValueComponentRatio)
                    dblDBKAmount1 = dblItemvFOBValueINR * ds.Tables(2).Rows(intLoop).Item("DBKPage") / 100

                    dblDBKAmount2 = ds.Tables(2).Rows(intLoop).Item("NetWt") * ds.Tables(2).Rows(intLoop).Item("InvoiceQty") _
                        * ds.Tables(2).Rows(intLoop).Item("DBKRate") / 1000
                    If dblDBKAmount2 <= 0 Then dblDBKAmount2 = dblDBKAmount1
                    dblDBKAmount += System.Math.Round(System.Math.Min(dblDBKAmount1, dblDBKAmount2), 2)
                Next
                ds.Tables(1).Rows(0).Item("DBKAmount") = dblDBKAmount
            Else
                ds.Tables(1).Rows(0).Item("DBKAmount") = 0
            End If
        End If
        ' --------------------------------------------------------------------

        ' --- Update Invoice Values ------------------------------------------
        strQry = "Update InvoiceHdr set " & _
            " vGoodsValue = " & ds.Tables(1).Rows(0).Item("vGoodsValue") & ", " & _
            " vGoodsValueINR = " & ds.Tables(1).Rows(0).Item("vGoodsValueINR") & ", " & _
            " vInvoiceValue = " & ds.Tables(1).Rows(0).Item("vInvoiceValue") & ", " & _
            " vInvoiceValueINR = " & ds.Tables(1).Rows(0).Item("vInvoiceValueINR") & ", " & _
            " vFOBValue = " & ds.Tables(1).Rows(0).Item("vFOBValue") & ", " & _
            " vFOBValueINR = " & ds.Tables(1).Rows(0).Item("vFOBValueINR") & ", " & _
            " DBKAmount = " & ds.Tables(1).Rows(0).Item("DBKAmount") & ", " & _
            " recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getDate() " & _
            " Where pRowID = '" & strInvoiceID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' --------------------------------------------------------------------

        ' --- Update Invoice Detail - Invoice & FOB Values -------------------
        strQry = " Update InvoicePODtl Set " & _
            " /* Select iDtl.NetValue, iHdr.vGoodsValue, iHdr.vInvoiceValue, iHdr.vFOBValue, */ " & _
            " NetInvoiceValue = iDtl.NetValue * (Case When iHdr.vGoodsValue > 0 Then iHdr.vInvoiceValue / iHdr.vGoodsValue Else 1 End), " & _
            " NetFOBValue = iDtl.NetValue * (Case When iHdr.vGoodsValue > 0 Then iHdr.vFOBValue / iHdr.vGoodsValue Else 1 End) " & _
            " From InvoicePODtl iDtl " & _
            " Inner Join InvoiceHdr iHdr on iHdr.pRowID = iDtl.InvHdrID " & _
            " Where iDtl.InvHdrID = '" & strInvoiceID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' --------------------------------------------------------------------
        Return True
    End Function
    Public Function GetInvoiceComponentValues(ByVal strInvoiceID As String, Optional ByVal Invoice As Boolean = False) As Double
        Dim dblComponentValue As Double

        ' --- Load Invoice Values --------------------------------------------
        strQry = " Select vFreight, vInsurance, vDuty, vForwarding, vCommission, vDiscount, vOtherDdn, vHandlingCharges, vAdditionalCharges, " & _
            " InvFreight, InvInsurance, InvDuty, InvForwarding, InvCommission, InvDiscount, InvOtherDdn, InvHandlingCharges, InvAdditionalCharges," & _
            " FOBFreight, FOBInsurance, FOBDuty, FOBForwarding, FOBCommission, FOBDiscount, FOBOtherDdn, FOBHandlingCharges, FOBAdditionalCharges," & _
            " vInvoiceValue, vFOBValue From InvoiceHdr Where pRowID = '" & strInvoiceID & "' "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return 0
        ' --------------------------------------------------------------------

        ' --- Compute Invoice Values -----------------------------------------
        dblComponentValue = 0
        If Invoice Then
            dblComponentValue = IIf(ds.Tables(0).Rows(0).Item("InvFreight") = 2, 0 - ds.Tables(0).Rows(0).Item("vFreight"), IIf(ds.Tables(0).Rows(0).Item("InvFreight") = 1, ds.Tables(0).Rows(0).Item("vFreight"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("InvInsurance") = 2, 0 - ds.Tables(0).Rows(0).Item("vInsurance"), IIf(ds.Tables(0).Rows(0).Item("InvInsurance") = 1, ds.Tables(0).Rows(0).Item("vInsurance"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("InvDuty") = 2, 0 - ds.Tables(0).Rows(0).Item("vDuty"), IIf(ds.Tables(0).Rows(0).Item("InvDuty") = 1, ds.Tables(0).Rows(0).Item("vDuty"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("InvForwarding") = 2, 0 - ds.Tables(0).Rows(0).Item("vForwarding"), IIf(ds.Tables(0).Rows(0).Item("InvForwarding") = 1, ds.Tables(0).Rows(0).Item("vForwarding"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("InvCommission") = 2, 0 - ds.Tables(0).Rows(0).Item("vCommission"), IIf(ds.Tables(0).Rows(0).Item("InvCommission") = 1, ds.Tables(0).Rows(0).Item("vCommission"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("InvDiscount") = 2, 0 - ds.Tables(0).Rows(0).Item("vDiscount"), IIf(ds.Tables(0).Rows(0).Item("InvDiscount") = 1, ds.Tables(0).Rows(0).Item("vDiscount"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("InvOtherDdn") = 2, 0 - ds.Tables(0).Rows(0).Item("vOtherDdn"), IIf(ds.Tables(0).Rows(0).Item("InvOtherDdn") = 1, ds.Tables(0).Rows(0).Item("vOtherDdn"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("InvHandlingCharges") = 2, 0 - ds.Tables(0).Rows(0).Item("vHandlingCharges"), IIf(ds.Tables(0).Rows(0).Item("InvHandlingCharges") = 1, ds.Tables(0).Rows(0).Item("vHandlingCharges"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("InvAdditionalCharges") = 2, 0 - ds.Tables(0).Rows(0).Item("vAdditionalCharges"), IIf(ds.Tables(0).Rows(0).Item("InvAdditionalCharges") = 1, ds.Tables(0).Rows(0).Item("vAdditionalCharges"), 0))
            If ds.Tables(0).Rows(0).Item("vInvoiceValue") > 0 Then dblComponentValue /= ds.Tables(0).Rows(0).Item("vInvoiceValue")
        Else
            dblComponentValue = IIf(ds.Tables(0).Rows(0).Item("FOBFreight") = 2, 0 - ds.Tables(0).Rows(0).Item("vFreight"), IIf(ds.Tables(0).Rows(0).Item("FOBFreight") = 1, ds.Tables(0).Rows(0).Item("vFreight"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("FOBInsurance") = 2, 0 - ds.Tables(0).Rows(0).Item("vInsurance"), IIf(ds.Tables(0).Rows(0).Item("FOBInsurance") = 1, ds.Tables(0).Rows(0).Item("vInsurance"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("FOBDuty") = 2, 0 - ds.Tables(0).Rows(0).Item("vDuty"), IIf(ds.Tables(0).Rows(0).Item("FOBDuty") = 1, ds.Tables(0).Rows(0).Item("vDuty"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("FOBForwarding") = 2, 0 - ds.Tables(0).Rows(0).Item("vForwarding"), IIf(ds.Tables(0).Rows(0).Item("FOBForwarding") = 1, ds.Tables(0).Rows(0).Item("vForwarding"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("FOBCommission") = 2, 0 - ds.Tables(0).Rows(0).Item("vCommission"), IIf(ds.Tables(0).Rows(0).Item("FOBCommission") = 1, ds.Tables(0).Rows(0).Item("vCommission"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("FOBDiscount") = 2, 0 - ds.Tables(0).Rows(0).Item("vDiscount"), IIf(ds.Tables(0).Rows(0).Item("FOBDiscount") = 1, ds.Tables(0).Rows(0).Item("vDiscount"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("FOBOtherDdn") = 2, 0 - ds.Tables(0).Rows(0).Item("vOtherDdn"), IIf(ds.Tables(0).Rows(0).Item("FOBOtherDdn") = 1, ds.Tables(0).Rows(0).Item("vOtherDdn"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("FOBHandlingCharges") = 2, 0 - ds.Tables(0).Rows(0).Item("vHandlingCharges"), IIf(ds.Tables(0).Rows(0).Item("FOBHandlingCharges") = 1, ds.Tables(0).Rows(0).Item("vHandlingCharges"), 0)) _
                + IIf(ds.Tables(0).Rows(0).Item("FOBAdditionalCharges") = 2, 0 - ds.Tables(0).Rows(0).Item("vAdditionalCharges"), IIf(ds.Tables(0).Rows(0).Item("FOBAdditionalCharges") = 1, ds.Tables(0).Rows(0).Item("vAdditionalCharges"), 0))

            If ds.Tables(0).Rows(0).Item("vFOBValue") > 0 Then dblComponentValue /= ds.Tables(0).Rows(0).Item("vFOBValue")
        End If

        ' --------------------------------------------------------------------
        Return dblComponentValue
    End Function
    Public Function RecalculateInvoiceValuesDomestic(ByVal strInvoiceID As String) As Boolean
        Dim intLoop As Integer
        Dim dblBaseValue As Double

        ' ======= Load Values =====================================================================================
        ' --- Load Invoice Item Details --------------------------------------
        strQry = " Select ISNULL(Sum(ShippedQty * ISNULL(AvgPrice,NetPrice)),0) As GoodsValue " & _
            " From InvoicePODtl Where InvHdrID = '" & strInvoiceID & "' "
        'strQry = " Select ISNULL(Sum(NetValue),0) As GoodsValue " & _
        '    " From InvoicePODtl Where InvHdrID = '" & strInvoiceID & "' "
        ' --------------------------------------------------------------------
        ' --- Load Invoice Header Values -------------------------------------
        strQry &= "           " & Chr(253) & "            " & _
            " Select vGoodsValue, vInvoiceValue, TaxType, WithForm, TaxAmount, IsTaxCorrect " & _
            " From InvoiceHdr Where pRowID = '" & strInvoiceID & "' "
        ' ---------------------------------------------------------------------
        ' --- Load Invoice Item Set Details - Tax ----------------------------
        strQry &= "           " & Chr(253) & "            " & _
            " Select TaxAmount = ISNULL(SUM(Case When iDtl.TaxPage > 0 Then (iDtl.InvoiceQty * iDtl.ItemPrice * iDtl.TaxPage) / 100 Else 0 End),0), " & _
            " IsTaxMissing = ISNULL(SUM(Case When iDtl.TaxPage < 0 Then 1 Else 0 End),0) " & _
            " From ( Select ISNULL(InvItem.ShippedQty * POItemDtl.QtySet,0) As InvoiceQty, ISNULL(POItemDtl.ItemPrice,0) As ItemPrice, " & _
            "           TaxPage = ISNULL(Case (iHdr.TaxType*10) + iHdr.WithForm " & _
            "                               When 11 Then POItemDtl.CSTwForm When 10 Then POItemDtl.CSTwoForm " & _
            "                               When 1 Then POItemDtl.VATwForm Else POItemDtl.VATwoForm End,-1) " & _
            "           From InvoicePODtl InvItem " & _
            "           Inner Join InvoiceHdr iHdr On iHdr.pRowID = InvItem.InvHdrID " & _
            "           Inner Join POItemHdr On POItemHdr.pRowID = InvItem.POItemHdrID " & _
            "           Inner Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            "           Where InvItem.InvHdrID = '" & strInvoiceID & "' " & _
            "      ) iDtl "
        ' --------------------------------------------------------------------
        ' --- Load Componenet Details ----------------------------------------
        strQry &= "           " & Chr(253) & "            " & _
            " Select pRowID, ComponentID, ComponentFormula, ComponentPage, ComponentValueModified, ComponentValue, InvoiceValue " & _
            " From InvoiceTaxDtl Where InvHdrID = '" & strInvoiceID & "' "
        ' --------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Or ds.Tables(1).Rows.Count < 1 Then Return True
        ' =========================================================================================================

        ' --- Compute Invoice Values -----------------------------------------
        ds.Tables(1).Rows(0).Item("vGoodsValue") = ds.Tables(0).Rows(0).Item("GoodsValue")
        If ds.Tables(2).Rows.Count > 0 Then
            ds.Tables(1).Rows(0).Item("TaxAmount") = ds.Tables(2).Rows(0).Item("TaxAmount")
            ds.Tables(1).Rows(0).Item("IsTaxCorrect") = IIf(ds.Tables(2).Rows(0).Item("IsTaxMissing") > 0, 0, 1)
        End If
        ds.Tables(1).Rows(0).Item("vInvoiceValue") = ds.Tables(1).Rows(0).Item("vGoodsValue") + ds.Tables(1).Rows(0).Item("TaxAmount")
        ' --------------------------------------------------------------------

        ' --- Compute Invoice Component Values -------------------------------
        For intLoop = 0 To ds.Tables(3).Rows.Count - 1
            If ds.Tables(3).Rows(intLoop).Item("ComponentValueModified") = 0 Then
                Select Case Val(ds.Tables(3).Rows(intLoop).Item("ComponentFormula"))
                    Case 1                 ' On Net Invoice Value
                        dblBaseValue = ds.Tables(1).Rows(0).Item("vInvoiceValue")
                    Case 2                 ' On Goods Value
                        dblBaseValue = ds.Tables(1).Rows(0).Item("vGoodsValue")
                    Case Else                ' On Tax
                        dblBaseValue = ds.Tables(1).Rows(0).Item("TaxAmount")
                End Select
                ds.Tables(3).Rows(intLoop).Item("ComponentValue") = System.Math.Round(dblBaseValue * ds.Tables(3).Rows(intLoop).Item("ComponentPage") / 100, 2)
            End If
            ds.Tables(1).Rows(0).Item("vInvoiceValue") = System.Math.Round(ds.Tables(1).Rows(0).Item("vInvoiceValue") + ds.Tables(3).Rows(intLoop).Item("ComponentValue"), 2)

            strQry = "Update InvoiceTaxDtl Set " & _
                " ComponentValue = " & ds.Tables(3).Rows(intLoop).Item("ComponentValue") & ", " & _
                " InvoiceValue = " & ds.Tables(1).Rows(0).Item("vInvoiceValue") & " " & _
                " Where pRowID = '" & ds.Tables(3).Rows(intLoop).Item("pRowID") & "' "
            CommonFxn.ExecuteQuery(strQry)
        Next
        ' --------------------------------------------------------------------

        ' --- Update Invoice Values ------------------------------------------
        strQry = "Update InvoiceHdr set " & _
            " vGoodsValue = " & ds.Tables(1).Rows(0).Item("vGoodsValue") & ", " & _
            " vGoodsValueINR = " & ds.Tables(1).Rows(0).Item("vGoodsValue") & ", " & _
            " vInvoiceValue = " & ds.Tables(1).Rows(0).Item("vInvoiceValue") & ", " & _
            " vInvoiceValueINR = " & ds.Tables(1).Rows(0).Item("vInvoiceValue") & ", " & _
            " vFOBValue = " & ds.Tables(1).Rows(0).Item("vInvoiceValue") & ", " & _
            " vFOBValueINR = " & ds.Tables(1).Rows(0).Item("vInvoiceValue") & ", " & _
            " TaxAmount = " & ds.Tables(1).Rows(0).Item("TaxAmount") & ", " & _
            " IsTaxCorrect = " & ds.Tables(1).Rows(0).Item("IsTaxCorrect") & ", " & _
            " recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getDate() " & _
            " Where pRowID = '" & strInvoiceID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' --------------------------------------------------------------------

        Return True
    End Function
    Private Function UpdateInvoiceValues(ByVal strInvoiceID As String) As Boolean
        Dim strQry As String
        Dim DataSet As DataSet

        ' -- Update Goods & Invoice Value to Invoice Header ---------------------------------
        strQry = "Select ISNULL(Sum(NetValue),0) As GoodsValue " & _
            " From InvoicePODtl Where InvoicePODtl.InvHdrID = '" & strInvoiceID & "' "
        DataSet = CommonFxn.GetData(strQry)

        strQry = " Update InvoiceHdr set " & _
            " vGoodsValue = " & DataSet.Tables(0).Rows(0).Item("GoodsValue") & ", " & _
            " vInvoiceValue = " & DataSet.Tables(0).Rows(0).Item("GoodsValue") & " " & _
            "           + vFreight + vInsurance + vDuty + vForwarding " & _
            "           - vCommission - vDiscount - vOtherDdn, " & _
            " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID =  '" & strInvoiceID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' -----------------------------------------------------------------------------------
        Return True
    End Function
#End Region

#End Region

#Region " Vessel Support Function "
    Public Function GetSampleValues(ByVal POItemHdrID As String) As Collection
        Dim strQry As String
        Dim ds As DataSet
        Dim colTemp As New Collection

        ' -- Load CBM & Weight from Sampling --------------------------------
        strQry = " Select SR.ICBM, SR.IWt From POItemHdr " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " Inner Join SampleRqstHdr SR On  SR.Status ='20' And sr.CustomerID = POHdr.CustomerID " & _
            "           And sr.VendorID = POHdr.VendorID And sr.ItemID = POItemHdr.ItemID " & _
            " Where POItemHdr.pRowID = '" & POItemHdrID & "' "
        ds = CommonFxn.GetData(strQry)

        If ds.Tables(0).Rows.Count > 0 Then
            colTemp.Add(ds.Tables(0).Rows(0).Item("ICBM"), "CBM")
            colTemp.Add(ds.Tables(0).Rows(0).Item("IWt"), "Weight")
        Else
            colTemp.Add(0, "CBM")
            colTemp.Add(0, "Weight")
        End If
        Return colTemp
    End Function
    'Function to get CBM and Weight from PO [Ashish]
    Public Function GetPOValues(ByVal POItemHdrID As String) As Collection
        Dim strQry As String
        Dim ds As DataSet
        Dim colTemp As New Collection

        ' -- Load CBM & Weight from PO-------------------------------
        strQry = " Select CBM, Weight From POItemHdr " & _
                 " Where POItemHdr.pRowID = '" & Trim(POItemHdrID) & "' "
        ds = CommonFxn.GetData(strQry)

        If ds.Tables(0).Rows.Count > 0 Then
            colTemp.Add(ds.Tables(0).Rows(0).Item("CBM"), "CBM")
            colTemp.Add(ds.Tables(0).Rows(0).Item("Weight"), "Weight")
        Else
            colTemp.Add(0, "CBM")
            colTemp.Add(0, "Weight")
        End If
        Return colTemp
    End Function
    Public Function GetVPTeamMode(ByVal strInvHdrAlias As String, ByVal strUserID As String, Optional ByVal strInvDtlAlias As String = "") As String
        Dim strView As String
        strView = " Select Min(Case trx.UserType When '05' Then '00' Else trx.UserType End) " & _
            " From (Select Min(tbl.UserType) As UserType From InvoicePODtl " & _
            "	        Inner Join POItemHdr on POItemHdr.pRowID = InvoicePODtl.POItemHdrID " & _
            "	        Inner Join (Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '01' And UT.SubTeamID = PO.MRTeam And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '02' And UT.SubTeamID = PO.LRID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '03' And UT.SubTeamID = PO.QRID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '04' And UT.SubTeamID = PO.QPAID And UT.UserID = '" & strUserID & "' " & _
            "		                UNION Select PO.pRowID, UT.UserType From POHdr PO, UserTeams UT Where UT.UserType = '00' And UT.SubTeamID = PO.TeamID And UT.UserID = '" & strUserID & "') tbl " & _
            "               On tbl.pRowID = POItemHdr.POID " & _
            "	        Where InvoicePODtl.InvHdrID = " & strInvHdrAlias & ".pRowID " & _
            "               " & IIf(Trim(strInvDtlAlias) = "", "", " And InvoicePODtl.pRowID = " & strInvDtlAlias & ".pRowID ") & " "
        If Trim(strInvDtlAlias) = "" Then
            strView &= "                   UNION              " & _
                "       Select '00' From UserTeams Where UserType = '02' And SubTeamID = " & strInvHdrAlias & ".LRID And UserID = '" & strUserID & "' "
        End If

        strView &= "                   UNION              " & _
            "	    Select '00' From UserTeams Where UserType = '05' And UserID = '" & strUserID & "') trx "
        Return strView
    End Function
    Public Function RemoveVessel(ByVal strVesselID As String, Optional ByVal blnDeleteAll As Boolean = False) As Boolean
        Dim intCanDelete As Int16
        intCanDelete = 0

        intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")

        ' -- Delete Container Cartons Detail ----------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From VesselContainerCartonsDtl " & _
            " Where VesselContainerRowID in (Select VesselContainerDtl.pRowID " & _
            "       From VesselContainerDtl Where VesselContainerDtl.pRowID = VesselContainerCartonsDtl.VesselContainerRowID " & _
            "           And VesselContainerDtl.VesselHdrID = '" & strVesselID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Delete Container Detail ------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From VesselContainerDtl Where VesselHdrID = '" & strVesselID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Reset Invoice Header ---------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Update InvoiceHdr set AWBNo = null, " & _
                " SBRemarks = '', SBNo = '', SBDate = null, EPCopyReceiptDate = Null " & _
                " Where InvoiceHdr.AWBNo in (Select VesselAWBDtl.pRowID " & _
            "       From VesselAWBDtl Where VesselAWBDtl.pRowID = InvoiceHdr.AWBNo " & _
            "           And VesselAWBDtl.VesselHdrID = '" & strVesselID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Delete AWB Details -----------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From VesselAWBDtl Where VesselHdrID = '" & strVesselID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        If blnDeleteAll Then
            ' -- Delete Initial Consolidations ------------------------------
            If intCanDelete >= 0 Then
                strQry = "Delete From VesselPOItemDtl Where VesselHdrID = '" & strVesselID & "' "
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If
            ' ---------------------------------------------------------------

            ' -- U D Ps -----------------------------------------------------
            If intCanDelete >= 0 Then
                intCanDelete = IIf(Not DeleteUDPs("67", strVesselID), -1, 0)
            End If
            ' ---------------------------------------------------------------

            ' -- Comments ---------------------------------------------------
            If intCanDelete >= 0 Then
                intCanDelete = IIf(Not DeleteComment("67", strVesselID), -1, 0)
            End If
            ' ---------------------------------------------------------------

            ' -- Enclosures -------------------------------------------------
            If intCanDelete >= 0 Then
                intCanDelete = IIf(Not DeleteEnclosures("67", strVesselID), -1, 0)
            End If
            ' ---------------------------------------------------------------
            ' -- Delete Vessel Header ---------------------------------------
            If intCanDelete >= 0 Then
                strQry = "Delete From VesselHeader where pRowID = '" & strVesselID & "' "
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If
            ' ---------------------------------------------------------------
        End If
        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return False
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return True
        End If

    End Function
    Public Function RemoveAWB(ByVal strVesselAWBID As String) As Boolean
        Dim intCanDelete As Int16
        intCanDelete = 0

        ' -- Reset Invoice Header ---------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Select ISNULL(Sum(vcc.NoOfCarton),0) As CartonsLoaded " & _
                " From InvoiceHdr iHdr " & _
                " Inner Join InvoicePack iPack on iPack.InvHdrID = iHdr.pRowID " & _
                " Inner Join VesselContainerCartonsDtl vcc on vcc.InvoicePackRowID = iPack.pRowID " & _
                " Where AWBNo = '" & strVesselAWBID & "' "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows(0).Item(0) > 0 Then intCanDelete = 0
        End If
        ' ---------------------------------------------------------------

        ' -- Reset Invoice Header ---------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Update InvoiceHdr set AWBNo = null, " & _
                " SBRemarks = '', SBNo = '', SBDate = null, EPCopyReceiptDate = Null " & _
                " Where AWBNo = '" & strVesselAWBID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Delete AWB Details -----------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From VesselAWBDtl Where pRowID = '" & strVesselAWBID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------
        Return intCanDelete >= 0
    End Function
    Public Function RemoveContainer(ByVal strVesselContainerID As String) As Boolean
        Dim intCanDelete As Int16
        intCanDelete = 0

        ' -- Delete Container Cartons Detail ----------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From VesselContainerCartonsDtl " & _
            " Where VesselContainerRowID = '" & strVesselContainerID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------

        ' -- Delete Container Detail ------------------------------------
        If intCanDelete >= 0 Then
            strQry = "delete From VesselContainerDtl Where pRowID = '" & strVesselContainerID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------------------------------------------------------------
        Return intCanDelete >= 0
    End Function
#End Region

#Region " Debit Note Supported Function "
    Public Function RemoveDebitNote(ByVal strDebitNoteID As String) As String
        Dim intCanDelete As Int16

        intCanDelete = 0
        strQry = " Select Count(*) From DNDtl " & _
           " Inner Join DNRcptDtl on DNRcptDtl.DNDtlID = DNDtl.pRowID " & _
           " Where DNDtl.DNHdrID='" & strDebitNoteID & "'"
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows(0).Item(0) > 0 Then Return "Amount has been received for this Debit Note. Cannot Delete Debit Note."

        strQry = " Select Count(*) From DNDtl " & _
            " Inner Join ClaimBHAdjustDtl cDtl on cDtl.DNDtlID = DNDtl.pRowID " & _
            " Where DNDtl.DNHdrID='" & strDebitNoteID & "'"
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows(0).Item(0) > 0 Then Return "Amount has been adjusted to settle Claims for this Debit Note. Cannot Delete Debit Note."

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

        ' -- Update Commission Date in Invoice Header -----------------------------
        ' Make the changes on 12-Aug-2011 for make the Commission Date null in the Invoice.
        strQry = " Update InvoiceHdr set " & _
            " CommissionDt = (Select Max(DNHdr.DNDt) From DNHdr, DNDtl " & _
            "                       Where DNDtl.DNHdrID = DNHdr.pRowID And DNHdr.Status <> 50 " & _
            "                               And DNDtl.DNHdrID <> '" & strDebitNoteID & "' " & _
            "                               And DNDtl.InvHdrID = InvoiceHdr.pRowID) " & _
            " Where InvoiceHdr.pRowID in (Select d.InvHdrID From DNDtl d Where d.DNHdrID = '" & strDebitNoteID & "') "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' -------------------------------------------------------------------------


        ' -- Update Commission Date in Invoice Header -----------------------------
        'If intCanDelete >= 0 Then
        '    If Not UpdateCommissionDate2Invoice(strDebitNoteID) Then
        '        intCanDelete = -1
        '    End If
        'End If

        ' -- Debit Note Tax Calculation -------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From CommisionNoteTaxCalculation Where InvoiceHdrID='" & strDebitNoteID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- Debit Note Details ---------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From DNDtl where  DnDtl.DNHdrID='" & strDebitNoteID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- Debit Note Header ----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From DNHdr Where pRowID='" & strDebitNoteID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete the Debit Note."
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function RemoveDeVendorbitNote(ByVal strDebitNoteID As String) As String
        Dim intCanDelete As Int16

        intCanDelete = 0
        'strQry = " Select Count(*) From VpoDNDtl " & _
        '   " Inner Join DNRcptDtl on DNRcptDtl.DNDtlID = DNDtl.pRowID " & _
        '   " Where DNDtl.DNHdrID='" & strDebitNoteID & "'"
        'ds = CommonFxn.GetData(strQry)
        'If ds.Tables(0).Rows(0).Item(0) > 0 Then Return "Amount has been received for this Debit Note. Cannot Delete Debit Note."

        'strQry = " Select Count(*) From VpoDNDtl " & _
        '    " Inner Join ClaimBHAdjustDtl cDtl on cDtl.DNDtlID = DNDtl.pRowID " & _
        '    " Where DNDtl.DNHdrID='" & strDebitNoteID & "'"
        'ds = CommonFxn.GetData(strQry)
        'If ds.Tables(0).Rows(0).Item(0) > 0 Then Return "Amount has been adjusted to settle Claims for this Debit Note. Cannot Delete Debit Note."

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

        '' -- Update Commission Date in Invoice Header -----------------------------
        '' Make the changes on 12-Aug-2011 for make the Commission Date null in the Invoice.
        'strQry = " Update InvoiceHdr set " & _
        '    " CommissionDt = (Select Max(DNHdr.DNDt) From DNHdr, DNDtl " & _
        '    "                       Where DNDtl.DNHdrID = DNHdr.pRowID And DNHdr.Status <> 50 " & _
        '    "                               And DNDtl.DNHdrID <> '" & strDebitNoteID & "' " & _
        '    "                               And DNDtl.InvHdrID = InvoiceHdr.pRowID) " & _
        '    " Where InvoiceHdr.pRowID in (Select d.InvHdrID From DNDtl d Where d.DNHdrID = '" & strDebitNoteID & "') "
        'If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' -------------------------------------------------------------------------


        ' -- Update Commission Date in Invoice Header -----------------------------
        'If intCanDelete >= 0 Then
        '    If Not UpdateCommissionDate2Invoice(strDebitNoteID) Then
        '        intCanDelete = -1
        '    End If
        'End If

        ' -- Debit Note Details ---------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From VPoDNDtl where  VPoDNDtl.VpoDNHdrID='" & strDebitNoteID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- Debit Note Header ----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From VPODNHdr Where pRowID='" & strDebitNoteID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete the Debit Note."
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function RemoveVendorPaymentDtl(ByVal strPayHdrID As String) As String
        Dim intCanDelete As Int16

        intCanDelete = 0

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

        ' -- Pay Dtl Details ---------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From PaymentDetailRcptDtl where  PaymentDetailID='" & strPayHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If


        ' -- Pay Header ----------------------------------------------------
        'Added Tracking on (CommonFxn.ExecuteQuery) DataAudit by Vivek Singh 22-Jan-2016
        If intCanDelete >= 0 Then
            strQry = "Delete From PaymentDetails Where pRowID='" & strPayHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPayHdrID, "Delete", "PaymentDetails")
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete the Vendor Payment Entry."
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function RemoveAgentCommissionNote(ByVal strCnHdrID As String) As String
        Dim intCanDelete As Int16

        intCanDelete = 0

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

        ' -- CN Dtl Details ---------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From CANoteDtl where  CANoteHdrID='" & strCnHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- CN Dtl Details ---------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From CANoteTaxCalculation where  CANoteHdr_ID='" & strCnHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- CN Header ----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From CANoteHdr Where pRowID='" & strCnHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete the Agent Commission Note."
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function RemoveAgentCommissioneNotePayment(ByVal strCnHdrID As String) As String
        Dim intCanDelete As Int16

        intCanDelete = 0

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

        ' -- CN Dtl Details ---------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From CNDtl where  CNHdrID=(Select pRowId from CnHdr where pRowId='" & strCnHdrID & "' and Status<>'65') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        'Tax Detail
        If intCanDelete >= 0 Then
            strQry = "Delete From CNTaxCalculation where  CNHdr_ID=(Select pRowId from CnHdr where pRowId='" & strCnHdrID & "' and Status<>'65')"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- CN Header ----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From CNHdr Where pRowID='" & strCnHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete the Agent Commission."
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function RemoveMonthlyExpenses(ByVal strpGenRowID As String) As String
        Dim intCanDelete As Int16

        intCanDelete = 0

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")



        ' -- Debit Note Details ---------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From GenMst where  pGenRowID='" & strpGenRowID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If



        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete the Expense(s)."
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function RemoveVendorInvLog(ByVal strpRowID As String) As String
        Dim intCanDelete As Int16

        intCanDelete = 0

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")



        ' -- Debit Note Details ---------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From VendorInvFileLog where  pRowID='" & strpRowID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If



        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete the Expense(s)."
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function SaveAgentCommissionNoteStatus(ByVal CNHdrID As String, ByVal strStatus As String, Optional ByVal strCancelMsg As String = "") As String

        strQry = " Update CANoteHdr Set Status = '" & strStatus & "', " & _
            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & CNHdrID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            Return "Cannot set Agent Commission Note status"
        End If


        Return ""
    End Function
    Public Function SaveAgentCommissionNotePaymentStatus(ByVal CNHdrID As String, ByVal strStatus As String, Optional ByVal strCancelMsg As String = "") As String

        strQry = " Update CNHdr Set Status = '" & strStatus & "', " & _
            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & CNHdrID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            Return "Cannot set status"
        End If


        Return ""
    End Function
    Public Function SaveVendoDebitNoteStatus(ByVal strDNHdrID As String, ByVal strStatus As String) As String

        strQry = " Update VPoDNHdr Set Status = '" & strStatus & "', " & _
            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strDNHdrID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            Return "Cannot set status"
        End If


        Return ""
    End Function
    Public Function SaveDebitNoteStatus(ByVal strDNHdrID As String, ByVal strStatus As String) As String

        strQry = " Update DNHdr Set Status = '" & strStatus & "', " & _
            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strDNHdrID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            Return "Cannot set status"
        End If

        If Val(strStatus) = 50 Then
            If Not UpdateCommissionDate2Invoice(strDNHdrID) Then
                Return "Cannot update Commission Date into Invoices."
            End If
        End If
        Return ""
    End Function
    Public Function UpdateCommissionDate2Invoice(ByVal strDNHdrID As String) As Boolean

        ' -- Update Commission Date in Invoice Header -----------------------------
        strQry = " Update InvoiceHdr set " & _
            " CommissionDt = (Select Max(DNHdr.DNDt) From DNHdr, DNDtl " & _
            "                       Where DNDtl.DNHdrID = DNHdr.pRowID And DNHdr.Status <> 50 " & _
            "                               And DNDtl.DNHdrID = '" & strDNHdrID & "' " & _
            "                               And DNDtl.InvHdrID = InvoiceHdr.pRowID) " & _
            " Where InvoiceHdr.pRowID in (Select d.InvHdrID From DNDtl d Where d.DNHdrID = '" & strDNHdrID & "') "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' -------------------------------------------------------------------------
        Return True
    End Function
    Public Function GetCurrencyConversionRate(ByVal strFromCurrID As String, ByVal strToCurrID As String) As Double
        Dim strQry As String
        Dim ds0 As DataSet

        ' ---- Load Conv Rate from other Debit Notes ----------------------
        strQry = " Select Top 1 tbl.CurrConv " & _
            " From ( Select DNDtl.CurrConv, DNDtl.pRowID, DNDtl.recDt " & _
            "           From DNDtl " & _
            "           Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
            "           Inner Join InvoiceHdr iHdr on iHdr.pRowID = DNDtl.InvHdrID " & _
            "           Where DNHdr.CurrencyID = '" & strToCurrID & "' " & _
            "                   And iHdr.CurrencyID = '" & strFromCurrID & "' " & _
            "                   And DNDtl.CurrConv > 0 " & _
            "                           UNION           " & _
            "         Select DNRcptDtl.CurrConv, DNRcptDtl.pRowID, DNRcptDtl.recDt " & _
            "           From DNRcptDtl " & _
            "           Inner Join DNRcptHdr on DNRcptHdr.pRowID = DNRcptDtl.RcptHdrID " & _
            "           Inner Join DNDtl on DNDtl.pRowID = DNRcptDtl.DNDtlID " & _
            "           Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
            "           Where DNRcptHdr.CurrencyID = '" & strToCurrID & "' " & _
            "                   And DNHdr.CurrencyID = '" & strFromCurrID & "' " & _
            "                   And DNDtl.CurrConv > 0 " & _
            "       ) tbl " & _
            " Order by tbl.pRowID Desc, tbl.recDt Desc "
        ds0 = CommonFxn.GetData(strQry)
        If ds0.Tables(0).Rows.Count > 0 Then
            Return ds0.Tables(0).Rows(0).Item("CurrConv")
        End If
        '------------------------------------------------------------------

        Return 0
    End Function

    Public Function SaveVendorPaymentstatus(ByVal PayHdrID As String, ByVal strStatus As String, Optional ByVal strCancelMsg As String = "") As String
        Dim ds As DataSet
        Dim iStatus As Integer
        strQry = "Select Status from PaymentDetails Where pRowID = '" & PayHdrID & "'  "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return "Record not exists!"
        iStatus = Val(ds.Tables(0).Rows(0).Item("Status"))
        If iStatus = 65 Then Return "Vendor Payment Entry Status already closed!"
        If iStatus = 50 Then Return "Vendor Payment Entry Status already canceled!"
        If (Val(strStatus) = 70) And iStatus <> 0 Then
            Return "can't approved!"
        End If
        If (Val(strStatus) = 65) And iStatus = 70 Then
            Return "first approved Payment Entry status than closed!"
        End If
        strQry = " Update PaymentDetails Set Status = '" & strStatus & "', " & _
            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & PayHdrID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            Return "Cannot set Vendor Payment Entry status"
        End If

        Return ""
    End Function
#End Region

#Region " Commission Receipt Supported Function "
    Public Function RemoveCommissionReceipt(ByVal strRcptID As String) As String
        Dim intCanDelete As Int16

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

        ' -- Commission Receipt Details ---------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From DNRcptDtl where DNRcptDtl.RcptHdrID='" & strRcptID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- Commission Receipt Header ----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From DNRcptHdr Where pRowID='" & strRcptID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete the Commission Receipt."
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function SaveCommissionReceiptStatus(ByVal strRcptHdrID As String, ByVal strStatus As String) As String
        strQry = " Update DNRcptHdr Set Status = '" & strStatus & "', " & _
            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strRcptHdrID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            Return "Cannot set status"
        End If

        Return ""
    End Function
#End Region

#Region " Delete Color Code "
    Public Sub RemoveColorCodeaaa(ByVal StrProwID As String)
        Dim intCanDelete As Int16


        intCanDelete = 0
        CommonFxn.ExecuteQuery("Begin Tran")

        ' -- Test Report Header -----------------------------------------
        If intCanDelete >= 0 Then
            strQry = " Delete From AssoColor Where AssoType='21' And AssoID ='" & StrProwID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")

        Else
            CommonFxn.ExecuteQuery("Commit Tran")

        End If
    End Sub
#End Region

#Region " Stock Support Function "
    'Public Sub GenerateChallanNo(ByRef dr00 As DataRow, Optional ByVal mSep As String = "-")
    '    Dim strSQL, strStorePref As String
    '    Dim ds00 As DataSet

    '    ' -- Generate Trx Seq No. -------------------------------------------------
    '    strSQL = "Select ISNULL(MAX(ChallanSrNo),0) as ChallanSrNo " & _
    '        " From ChallanHdr " & _
    '        " Where StoreID = '" & Trim(dr00.Item("StoreID")) & "' " & _
    '        "   And CompanyID = '" & Trim(dr00.Item("CompanyID")) & "' " & _
    '        "   And FinYearID = '" & Trim(dr00.Item("FinYearID")) & "' "
    '    If InStr("__11__12__31__", "_" & Format(Val(dr00.Item("TrxType")), "00") & "_") > 0 Then            ' Receipt
    '        dr00.Item("recType") = "R"
    '        strSQL &= " And Convert(int, TrxType) in (11, 31) "
    '    ElseIf InStr("__26__36__46__", "_" & Format(Val(dr00.Item("TrxType")), "00") & "_") > 0 Then    ' Issues
    '        dr00.Item("recType") = "I"
    '        strSQL &= " And Convert(int, TrxType) in (26, 36, 46) "
    '    Else        ' Opening Stock, Physical Stock-taking
    '        dr00.Item("recType") = IIf(Val(dr00.Item("TrxType")) = 86, "P", IIf(Val(dr00.Item("TrxType")) = 81, "O", "Z"))
    '        strSQL &= " And Convert(int, TrxType) = " & Val(dr00.Item("TrxType")) & " "
    '    End If
    '    ds00 = CommonFxn.GetData(strSQL)
    '    dr00.Item("ChallanSrNo") = ds00.Tables(0).Rows(0).Item(0) + 1
    '    ' -------------------------------------------------------------------------

    '    ' -- Generate Challan No. -------------------------------------------------
    '    strStorePref = FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(dr00.Item("StoreID")) & "'", "Abbrv")
    '    dr00.Item("ChallanNo") = Trim(strStorePref) _
    '        & IIf(Trim(strStorePref) = "", "", mSep) _
    '        & dr00.Item("recType") _
    '        & mSep & Format(dr00.Item("ChallanSrNo"), "0")
    '    ' -------------------------------------------------------------------------
    'End Sub
    Public Function GetChallanQtyCaption(ByVal strTrxTypeID As String, Optional ByVal intQtyType As Int16 = 0) As String
        Dim strCaption As String

        Select Case intQtyType
            Case 1                  ' Physical Quantity
                Select Case Val(strTrxTypeID)
                    Case 11       ' Receive from Vendor
                        strCaption = "Physical"
                    Case 12       ' Receive from Production
                        strCaption = "Received"
                    Case 13       ' Receive from Processor
                        strCaption = "Physical"
                    Case 14       ' Receive from Jobworker
                        strCaption = "Physical"
                    Case 53       ' Return from Processor
                        strCaption = "Physical"
                    Case 54       'Return from Jobworker
                        strCaption = "Physical"
                    Case 31       ' Receive from Store
                        strCaption = "Received"
                    Case 33       ' Return to Processor
                        strCaption = "Returned"
                    Case 34       ' Return to Jobworker
                        strCaption = "Returned"
                    Case 36       ' Return to Vendor
                        strCaption = "Returned"
                    Case 46       ' Dispatch to Customer
                        strCaption = "Dispatched"
                    Case 86       ' Physical Stock-taking
                        strCaption = "Shortage"
                    Case Else
                        strCaption = "Physical"
                End Select
            Case 2                  ' Accepted Quantity
                Select Case Val(strTrxTypeID)
                    Case 11       ' Receive from Vendor
                        strCaption = "Accepted"
                    Case 13       ' Receive from Processor
                        strCaption = "Accepted"
                    Case 14       ' Receive from Jobworker
                        strCaption = "Accepted"
                    Case 53       ' Return from Processor
                        strCaption = "Accepted"
                    Case 54       'Return from Jobworker
                        strCaption = "Accepted"
                    Case 86       ' Physical Stock-taking
                        strCaption = "Excess"
                    Case Else
                        strCaption = "Accepted"
                End Select
            Case Else               ' Quantity
                Select Case Val(strTrxTypeID)
                    Case 11       ' Receive from Vendor
                        strCaption = "Received"
                    Case 12       ' Receive from Production
                        strCaption = "Produced"
                    Case 13       ' Receive from Processor
                        strCaption = "Received"
                    Case 14       ' Receive from Jobworker
                        strCaption = "Received"
                    Case 53       ' Return from Processor
                        strCaption = "Received"
                    Case 54       'Return from Jobworker
                        strCaption = "Received"
                    Case 23       ' Issue to Processor
                        strCaption = "Issued"
                    Case 24       ' Issue to Jobworker
                        strCaption = "Issued"
                    Case 26       ' Issue to Store
                        strCaption = "Issued"
                    Case 31       ' Receive from Store
                        strCaption = "Issued"
                    Case 33       ' Return to Processor
                        strCaption = "Reprocess"
                    Case 34       ' Return to Jobworker
                        strCaption = "Alteration"
                    Case 36       ' Return to Vendor
                        strCaption = "Rejected"
                    Case 46       ' Dispatch to Customer
                        strCaption = "Invoiced"
                    Case 81       ' Opening Stock
                        strCaption = "Opening<br />Balance"
                    Case 86       ' Physical Stock-taking
                        strCaption = "Physical<br />Stock"
                    Case Else
                        strCaption = "Quantity"
                End Select
        End Select

        Return strCaption
    End Function
    Public Function RemoveStockTransactionDetail(ByVal strChlnHdrID As String, ByVal strChlnDtlID As String, Optional ByVal blnAllColors As Boolean = False) As Boolean
        Dim intCanDelete As Int16

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

        ' ---------- Challan All records for the Item -------------
        If intCanDelete >= 0 Then
            strQry = "Delete from ChallanIssueAgainstReceived Where ChallanDtlID_I  In " & _
               " (Select Dtl.pRowID from ChallanDtl Dtl Inner Join ChallanHdr Hdr on Hdr.pRowID=Dtl.ChallanHdrID Where  " & IIf(strChlnDtlID <> "", "Dtl.pRowID='" & strChlnDtlID & "'", "Hdr.pRowID='" & strChlnHdrID & "'") & " )  "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)

            strQry = "Delete ChallanDtl Where ChallanDtl.ItemID " & IIf(blnAllColors, "", "+'|'+ISNULL(ChallanDtl.ColorID,'')") & " " & _
                "   in (Select cDtl.ItemID " & IIf(blnAllColors, "", "+'|'+ISNULL(ChallanDtl.ColorID,'')") & " From ChallanDtl cDtl " & _
                "           Where cDtl.ItemID = ChallanDtl.ItemID " & _
                "               " & IIf(blnAllColors, "", " And ISNULL(cDtl.ColorID,'') = ISNULL(ChallanDtl.ColorID,'')") & " " & _
                "               And cDtl.pRowID = '" & strChlnDtlID & "') " & _
                "   And ChallanDtl.ChallanHdrID = '" & strChlnHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return False
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return True
        End If
    End Function
    Public Function RemoveStockTransaction(ByVal strStoreID As String, ByVal strTrxTypeID As String, ByVal strChlnHdrID As String, ByVal intCurrentStatus As Integer) As Boolean
        Dim intCanDelete As Int16

        ' ---------- Validate Challan -----------------------
        If intCurrentStatus > 0 Then Return False
        ' ---------------------------------------------------

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        If intCanDelete >= 0 Then
            intCanDelete = IIf(CommonFxn.CheckForeignKey("ChallanHdr", "", strChlnHdrID), -1, 0)
        End If

        ' ---------- Challan Item PO Ref Detail -------------
        If intCanDelete >= 0 Then
            strQry = "Delete from ChallanIssueAgainstReceived Where ChallanDtlID_I  In " & _
             " (Select Dtl.pRowID from ChallanDtl Dtl Inner Join ChallanHdr Hdr on Hdr.pRowID=Dtl.ChallanHdrID Where  Hdr.pRowID='" & strChlnHdrID & "')  "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)

            strQry = "Delete ChallanPODtl Where ChallanPODtl.ChallanDtlID " & _
                "   in (Select ChallanDtl.pRowID From ChallanDtl " & _
                "           Where ChallanDtl.pRowID = ChallanPODtl.ChallanDtlID " & _
                "               And ChallanDtl.ChallanHdrID = '" & strChlnHdrID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' ---------- Challan Hdr Comments Log ---------------
        If intCanDelete >= 0 Then
            strQry = "Delete CommentLog where CommentLog.CommentHdrID " & _
            " in (Select Comment.pRowID From Comment " & _
            "           Where Comment.pRowID = CommentLog.CommentHdrID " & _
            "               And Comment.ContextType = '36' And Comment.ContextID = '" & strChlnHdrID & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' ---------- Challan Hdr Comments -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete Comment where ContextType = '36' And ContextID = '" & strChlnHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' ---------- Challan Hdr Enclosures -----------------
        If intCanDelete >= 0 Then
            strQry = "Delete Enclosures where ContextType = '36' And ContextID = '" & strChlnHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        '--------------- Challan Item Detail ----------------
        If intCanDelete >= 0 Then
            strQry = "Delete From ChallanDtl where ChallanHdrID = '" & strChlnHdrID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' ---------- Challan Hdr ----------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete from  ChallanHdr where pRowID = '" & strChlnHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strChlnHdrID, "Deletion", "ChallanHdr")
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return False
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return True
        End If
    End Function
    Public Function SaveStockTransactionStatus(ByVal strStoreID As String, ByVal strTrxTypeID As String, ByVal strChlnHdrID As String, ByVal intCurrentStatus As Integer, ByVal intNewStatus As Integer, Optional ByVal strMaterialtype As String = "1") As Boolean
        Dim blnEdit, blnApprove As Boolean
        If Val(strMaterialtype) = 1 Then
            blnEdit = CommonFxn.GetOption("302021011", Trim(strStoreID))
            blnApprove = CommonFxn.GetOption("302021012", Trim(strStoreID))
        ElseIf Val(strMaterialtype) = 0 Then
            blnEdit = CommonFxn.GetOption("302022011", Trim(strStoreID))
            blnApprove = CommonFxn.GetOption("302022012", Trim(strStoreID))
        End If

        ' ---------- Validate Challan -----------------------
        If intNewStatus = intCurrentStatus Then Return True
        If Not blnEdit And Not blnApprove Then Return True
        If intCurrentStatus > 0 And IsChallanInUse(strTrxTypeID, strChlnHdrID) Then Return False
        If intNewStatus = 20 And intCurrentStatus > 0 Then
            Return False
        ElseIf Val(strTrxTypeID) = 86 And intNewStatus = 65 And (intCurrentStatus <> 20 Or Not blnApprove) Then
            Return False
        ElseIf intNewStatus = 50 And (intCurrentStatus < 20 Or (intCurrentStatus = 65 And Not blnApprove)) Then
            Return False
        ElseIf intNewStatus = 0 And intCurrentStatus = 65 And Not blnApprove Then
            Return False
        End If
        ' ---------------------------------------------------

        If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then Return False
        ' ---------- Update Challan Header ------------------
        strQry = " Update ChallanHdr set Status = " & intNewStatus & ", " & _
            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strChlnHdrID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return False
        End If
        ' ---------------------------------------------------

        ' == Physical Stock-taking ===================================================================================
        ' -- if Ready - Calculate Books's Stock -------------
        If Val(strTrxTypeID) = 86 And intNewStatus = 20 Then
            If Not UpdateStockInHand(strTrxTypeID, strChlnHdrID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Return False
            End If
        End If
        ' ---------------------------------------------------

        ' -- If Approved - Calculate Shortage / Excess ------
        If Val(strTrxTypeID) = 86 And intNewStatus = 65 Then
            strQry = " Update ChallanDtl set " & _
                " Qty = (Case When PhysicalStockQty > StockQty Then PhysicalStockQty - StockQty Else StockQty - PhysicalStockQty End), " & _
                " recType = (Case When PhysicalStockQty > StockQty Then 'I' Else 'O' End), " & _
                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where ChallanHdrID = '" & strChlnHdrID & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Return False
            End If
        End If
        ' ---------------------------------------------------
        ' ============================================================================================================
        CommonFxn.ExecuteQuery("Commit Tran")

        Return True
    End Function
    Public Function IsChallanInUse(ByVal strTrxTypeID As String, ByVal strChlnHdrID As String) As Boolean
        Dim strSQL As String

        strSQL = ""
        Select Case Val(strTrxTypeID)
            Case 11             ' 11 - Receipt from Vendor   -> Check If the goods are returned
                strSQL = "Select ISNULL(Sum(t.Count),0) From (" & _
                    "       Select Count(*) As [Count] From ChallanDtl cDtl " & _
                    "       Inner Join ChallanDtl cRtnDtl on cRtnDtl.ChallanDtlID = cDtl.pRowID " & _
                    "       Where cDtl.ChallanHdrID = '" & Trim(strChlnHdrID) & "' "
                strSQL &= " Union "
                strSQL &= " Select Count(*) As [Count] From ChallanIssueAgainstReceived IR " & _
                    "       Inner Join ChallanPODtl po On po.pRowID = IR.ChallanPODtlID_R " & _
                    "       Inner Join ChallanDtl dtl On dtl.pRowID = po.ChallanDtlID " & _
                    "       Inner Join ChallanHdr hdr On hdr.pRowID = dtl.ChallanHdrID " & _
                    "       Where hdr.pRowID = '" & Trim(strChlnHdrID) & "'" & _
                    ") t "
            Case 26             ' 26 - Issue to Store        -> Check If the challan is received
                strSQL = " Select Count(*) From ChallanHdr cHdr " & _
                    " Where cHdr.ChallanRefID = '" & Trim(strChlnHdrID) & "' "
            Case 46             ' 46 - Dispatch to Customer  -> Check If the Invoice is sailed-out
                strSQL = " Select Count(*) From ChallanHdr cHdr " & _
                    " Inner Join InvoiceHdr iHdrRef on iHdrRef.pRowID = cHdr.InvoiceRefID " & _
                    " Inner join VesselAWBDtl iHdrRefAWB On iHdrRefAWB.pRowID = iHdrRef.AWBNo " & _
                    " Inner join VesselHeader iHdrRefVsl On iHdrRefVsl.pRowID = iHdrRefAWB.VesselHdrID " & _
                    " Where cHdr.ChallanRefID = '" & Trim(strChlnHdrID) & "' And iHdrRefVsl.ActETD is not null "
            Case 13, 14             ' 13,14 - Received From Processor/Job Worker  -> Check if reference added in [Select Issue Stock]
                strSQL = " Select Count(*) From ChallanIssueAgainstReceived IR " & _
                    " Inner Join ChallanPODtl po On po.pRowID = IR.ChallanPODtlID_R " & _
                    " Inner Join ChallanDtl dtl On dtl.pRowID = po.ChallanDtlID " & _
                    " Inner Join ChallanHdr hdr On hdr.pRowID = dtl.ChallanHdrID " & _
                    " Where hdr.pRowID = '" & Trim(strChlnHdrID) & "'"
            Case 101             ' 101 -   -> Check if this challan is referenced in  and that (Receive entry) challan is referenced in [Select Issue Stock]
                strSQL = " Select Count(*) From ChallanIssueAgainstReceived IR " & _
                    " Inner Join ChallanPODtl po On po.pRowID = IR.ChallanPODtlID_R " & _
                    " Inner Join ChallanDtl dtl On dtl.pRowID = po.ChallanDtlID " & _
                    " Inner Join ChallanHdr hdr On hdr.pRowID = dtl.ChallanHdrID " & _
                    " Where hdr.ChallanRefID = '" & Trim(strChlnHdrID) & "'"
            Case Else
                Return False
        End Select
        ds = CommonFxn.GetData(strSQL)
        Return ds.Tables(0).Rows(0).Item(0) > 0
    End Function

#Region " Compute Stock in-hand "
    Public Function GetStockInHand(ByVal strStoreID As String, ByVal strCompanyID As String, ByVal strFinYearID As String, ByVal strStockDt As String, ByVal strItemID As String, ByVal intIsColor As Int16, ByVal intIsSize As Int16, ByVal intIsExpiry As Int16, ByVal strColorID As String, ByVal strExpiryDt As String, ByVal strSizeID As String, Optional ByVal strMaterialType As String = "1") As Double
        Dim colKey As New Collection()
        Dim dt As DataTable
        Dim dbl0StkQty As Double

        ' -- Initialize Collection Valiables -------------------------------
        colKey.Add(0, "StoreWise")
        colKey.Add(0, "CompanyWise")
        colKey.Add(strStoreID, "StoreID")
        colKey.Add(strCompanyID, "CompanyID")
        colKey.Add(strFinYearID, "FinYearID")
        colKey.Add(strStockDt, "AsOnDate")

        colKey.Add(strItemID, "ItemID")
        colKey.Add(intIsColor, "IsColor")
        colKey.Add(intIsSize, "IsSize")
        colKey.Add(intIsExpiry, "IsExpiry")

        colKey.Add(0, "ColorWise")
        colKey.Add(1, "SizeWise")
        colKey.Add(0, "ExpiryWise")
        colKey.Add(strColorID, "ColorID")
        colKey.Add(strSizeID, "SizeID")
        colKey.Add(strExpiryDt, "ExpiryDt")
        colKey.Add(strMaterialType, "MaterialType")
        ' ------------------------------------------------------------------

        ' -- Get Stock-in-hand ---------------------------------------------
        dt = StockInHand(colKey)
        If dt.Rows.Count > 0 Then
            dbl0StkQty = dt.Compute("Sum(StockQty)", "1=1")
        Else
            dbl0StkQty = 0
        End If

        'dbl0StkQty = StockInHand(colKey).Compute("Sum(StockQty)", "1=1")
        If IsDBNull(dbl0StkQty) Then dbl0StkQty = 0
        ' ------------------------------------------------------------------

        Return dbl0StkQty
    End Function
    '--------------Changed by Vinay Rai .....for material and style--------------
    Public Function StockInHand(ByVal colSend As Collection, Optional ByVal UseFinancialYearID As Boolean = True) As DataTable
        Dim strStkQry, strStkSelect, strStkWhere, strValue, strAsOnDate, strValue1, strMaterialType As String
        Dim blnValue As Boolean
        Dim dsStk As DataSet
        Dim colFinYr As Collection

        strStkSelect = "" : strStkWhere = ""
        ' ------ As On Date ---------------------------------
        strAsOnDate = Trim(FrontObject.GetCollection(colSend, "AsOnDate"))
        If Trim(strAsOnDate) <> "" Then
            strStkWhere &= " And DateAdd(d, -1, StockDt) < '" & CommonFxn.DateCheck.GetStringToDate(strAsOnDate, 0) & "' "
        End If
        ' ---------------------------------------------------
        '--------------Vinay Rai--------------Material Type 0 for Material and 1 for Style---------
        strMaterialType = Trim(FrontObject.GetCollection(colSend, "MaterialType"))
        '-----------------------------------------------------------------------------------------
        ' ------ Fiscal Year --------------------------------
        If UseFinancialYearID Then
            strValue = Trim(FrontObject.GetCollection(colSend, "FinYearID"))
            strValue1 = IIf(Trim(strAsOnDate) <> "", strAsOnDate, CommonFxn.DateCheck.DateToString(Now(), intDtFormat))
            If Trim(strValue) <> "" Then
                strStkWhere &= " And FinYearID = '" & Trim(strValue) & "' "
            Else
                colFinYr = CommonFxn.GetFiscalYear(strValue1)
                strStkWhere &= " And FinYearID = '" & Trim(colFinYr.Item("FiscalYearID")) & "' "
            End If
        End If
        ' ---------------------------------------------------

        ' ------ Item ---------------------------------------
        strValue = Trim(FrontObject.GetCollection(colSend, "ItemID"))
        If Trim(strValue) <> "" Then
            strStkWhere &= " And ItemID = '" & Trim(strValue) & "' "
        Else
            strStkSelect &= IIf(Trim(strStkSelect) = "", "", ",") & "ItemID "
        End If
        ' ---------------------------------------------------

        ' ------ Store --------------------------------------
        strValue = Trim(FrontObject.GetCollection(colSend, "StoreID"))
        blnValue = Val(FrontObject.GetCollection(colSend, "StoreWise")) > 0
        If Trim(strValue) <> "" Then
            strStkWhere &= " And StoreID = '" & Trim(strValue) & "' "
        ElseIf blnValue Then
            strStkSelect &= IIf(Trim(strStkSelect) = "", "", ",") & "StoreID "
        End If
        ' ---------------------------------------------------

        ' ------ Company ------------------------------------
        strValue = Trim(FrontObject.GetCollection(colSend, "CompanyID"))
        blnValue = Val(FrontObject.GetCollection(colSend, "CompanyWise")) > 0
        If Trim(strValue) <> "" Then
            strStkWhere &= " And CompanyID = '" & Trim(strValue) & "' "
        ElseIf blnValue Then
            strStkSelect &= IIf(Trim(strStkSelect) = "", "", ",") & "CompanyID "
        End If
        ' ---------------------------------------------------

        '---------MaterialType--------------------------------
        If Trim(strMaterialType) <> "" Then
            strStkWhere &= " And numVal1 = '" & Trim(strMaterialType) & "' "
        End If
        '-----------------------------------------------------
        ' ------ Color --------------------------------------
        If Val(FrontObject.GetCollection(colSend, "IsColor")) > 0 Then
            strValue = Trim(FrontObject.GetCollection(colSend, "ColorID"))
            blnValue = Val(FrontObject.GetCollection(colSend, "ColorWise")) > 0
            If Trim(strValue) <> "" Then
                strStkWhere &= " And Isnull(ColorID,'') = '" & Trim(strValue) & "' "
            ElseIf blnValue Then
                strStkSelect &= IIf(Trim(strStkSelect) = "", "", ",") & "ColorID "
            End If
        Else
            strStkWhere &= " And ColorID is null "
        End If
        ' ---------------------------------------------------

        ' ------ Size ---------------------------------------
        If Val(strMaterialType) = 0 Then
            'Toram Customization Because InHand Stock Not Display Properly if Material Width Is Applicable By DK(30JUL2015)
            If Val(FrontObject.GetCollection(colSend, "IsSize")) > 0 Then
                strValue = Trim(FrontObject.GetCollection(colSend, "SizeID"))
                strStkWhere &= " And Isnull(SizeID,'0') = '" & Trim(IIf(strValue = "", "0", strValue)) & "' "
            End If
        Else
            If Val(FrontObject.GetCollection(colSend, "IsSize")) > 0 Then
                strValue = Trim(FrontObject.GetCollection(colSend, "SizeID"))
                blnValue = Val(FrontObject.GetCollection(colSend, "SizeWise")) > 0
                If Trim(strValue) <> "" Then
                    strStkWhere &= " And Isnull(SizeID,'') = '" & Trim(strValue) & "' "
                ElseIf blnValue Then
                    strStkSelect &= IIf(Trim(strStkSelect) = "", "", ",") & "SizeID "
                End If
            Else
                strStkWhere &= " And SizeID is null "
            End If
        End If

        ' ---------------------------------------------------

        ' ------ Expiry -------------------------------------
        If Val(FrontObject.GetCollection(colSend, "IsExpiry")) > 0 Then
            strValue = Trim(FrontObject.GetCollection(colSend, "ExpiryDt"))
            blnValue = Val(FrontObject.GetCollection(colSend, "ExpiryWise")) > 0
            If Trim(strValue) <> "" Then
                strStkWhere &= " And ExpiryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(strValue, intDtFormat) & " "
            ElseIf blnValue Then
                strStkSelect &= IIf(Trim(strStkSelect) = "", "", ",") & "ExpiryDt "
            End If
        Else
            strStkWhere &= " And ExpiryDt is null "
        End If
        ' ---------------------------------------------------

        ' ------ Load Stock Data ----------------------------
        strStkQry = "Select " & IIf(Trim(strStkSelect) = "", "", strStkSelect & ", ") & " ISNULL(Sum(StockQty),0) As StockQty " & _
            " From StockDetail " & _
            " Where 1=1 " & strStkWhere & "" & _
            " " & IIf(Trim(strStkSelect) = "", "", " Group by " & strStkSelect) & " "
        dsStk = CommonFxn.GetData(strStkQry)
        ' ---------------------------------------------------
        Return dsStk.Tables(0)
    End Function

    Public Function UpdateStockInHand(ByVal strTrxTypeID As String, ByVal strChlnHdrID As String) As Boolean
        ' -- Update Stock in-hand ------------------------------------------
        If InStr("__23__24__26__86__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
            strQry = " Update ChallanDtl set StockQty " & _
                "       = ISNULL((Select ISNULL(Sum(StockQty),0) As StockQty From StockDetail Stk " & _
                "                   Where Stk.StoreID = ChallanHdr.StoreID And Stk.CompanyID = ChallanHdr.CompanyID  " & _
                " 		                /*And Stk.FinYearID = ChallanHdr.FinYearID*/ And DateAdd(d, -1, Stk.StockDt) < ChallanHdr.StockDt " & _
                " 		                And Stk.ItemID = ChallanDtl.ItemID And ISNULL(Stk.ColorID,'') = ISNULL(ChallanDtl.ColorID,'') " & _
                " 		                And ISNULL(Stk.SizeID,'') = ISNULL(ChallanDtl.SizeID,'') And ISNULL(Stk.ExpiryDt,'') = ISNULL(ChallanDtl.ExpiryDt,'') ),0), " & _
                " recDt = getDate(), recUser = '" & CommonFxn.User.ID & "'" & _
                " From ChallanDtl " & _
                " Inner Join ChallanHdr on ChallanHdr.pRowID = ChallanDtl.ChallanHdrID " & _
                " Where ChallanHdr.pRowID = '" & Trim(strChlnHdrID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        End If
        ' ------------------------------------------------------------------

        ' == Insert Stock in-hand Records - Physical Stock-taking ====================================================
        Dim intUpLoop As Integer
        Dim strNewRowID As String
        Dim dsUpStk As DataSet
        If Val(strTrxTypeID) = 86 Then
            ' -- Load Stock as per Books not found physically ------------------
            strQry = " Select stk.ItemID, ISNULL(itm.UnitID,'') As UnitID, ISNULL(stk.ColorID,'') As ColorID, " & _
                " ISNULL(stk.SizeID,'') As SizeID, stk.ExpiryDt, SUM(stk.StockQty) As StockQty " & _
                " From StockDetail stk " & _
                " Inner Join ItemMst itm on itm.pRowID = stk.ItemID " & _
                " Inner Join ChallanHdr cHdr on cHdr.pRowID = '" & Trim(strChlnHdrID) & "' " & _
                " Where stk.StoreID = cHdr.StoreID And stk.CompanyID = cHdr.CompanyID " & _
                " 	        And stk.FinYearID = cHdr.FinYearID And DateAdd(d, -1, Stk.StockDt) < cHdr.StockDt " & _
                " Group by stk.ItemID, itm.UnitID, stk.ColorID, stk.SizeID, stk.ExpiryDt " & _
                " Having stk.ItemID +'|'+ ISNULL(stk.ColorID,'') +'|'+ ISNULL(stk.SizeID,'') +'|'+ ISNULL(Convert(varchar,stk.ExpiryDt),'') " & _
                " 	not in (Select cDtl.ItemID +'|'+ ISNULL(cDtl.ColorID,'') +'|'+ ISNULL(cDtl.SizeID,'') +'|'+ ISNULL(Convert(varchar,cDtl.ExpiryDt),'') " & _
                " 		From ChallanDtl cDtl " & _
                " 		Where cDtl.ItemID = stk.ItemID And ISNULL(cDtl.ColorID,'') = ISNULL(stk.ColorID,'') " & _
                " 			And ISNULL(cDtl.SizeID,'') = ISNULL(stk.SizeID,'') " & _
                " 			And ISNULL(cDtl.ExpiryDt,'') = ISNULL(stk.ExpiryDt,'') And cDtl.ChallanHdrID = '" & Trim(strChlnHdrID) & "') "
            dsUpStk = CommonFxn.GetData(strQry)
            ' ------------------------------------------------------------------

            ' -- Insert Records ------------------------------------------------
            strNewRowID = ""
            For intUpLoop = 0 To dsUpStk.Tables(0).Rows.Count - 1
                If dsUpStk.Tables(0).Rows(intUpLoop).Item("StockQty") > 0 Then
                    ' If Trim(strNewRowID) = "" Then
                    strNewRowID = CommonFxn.GenerateNewID("ChallanDtl")
                    'Else
                    '    strNewRowID = Mid(strNewRowID, 1, 3) & Format(Val(Mid(strNewRowID, 3)), Replace(Space(7), " ", "0"))
                    'End If
                    strQry = " Insert Into ChallanDtl( pRowID, LocID, ChallanHdrID, ItemID, UnitID, ColorID, SizeID, " & _
                        " ExpiryDt, Rate, StockDt, ChallanDtlID, POItemDtlID, " & _
                        " Qty, PhysicalQty, AcceptedQty, RejectedQty, PhysicalStockQty, StockQty, " & _
                        " Remarks, recType, recDirty, recEnable, recUser, recDt, recAddUser, recAddDt ) " & _
                        " values ( '" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(strChlnHdrID) & "', '" & Trim(dsUpStk.Tables(0).Rows(intUpLoop).Item("ItemID")) & "', " & _
                        " " & IIf(Trim(dsUpStk.Tables(0).Rows(intUpLoop).Item("UnitID")) = "", "null", "'" & Trim(dsUpStk.Tables(0).Rows(intUpLoop).Item("UnitID")) & "'") & ", " & _
                        " " & IIf(Trim(dsUpStk.Tables(0).Rows(intUpLoop).Item("ColorID")) = "", "null", "'" & Trim(dsUpStk.Tables(0).Rows(intUpLoop).Item("ColorID")) & "'") & ", " & _
                        " " & IIf(Trim(dsUpStk.Tables(0).Rows(intUpLoop).Item("SizeID")) = "", "null", "'" & Trim(dsUpStk.Tables(0).Rows(intUpLoop).Item("SizeID")) & "'") & ", " & _
                        " " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dsUpStk.Tables(0).Rows(intUpLoop).Item("ExpiryDt"), intDtFormat), intDtFormat) & ", " & _
                        " 0, null, null, null, " & _
                        " " & _
                        " 0, 0, 0, 0, 0, " & _
                        " " & Val(dsUpStk.Tables(0).Rows(intUpLoop).Item("StockQty")) & ", " & _
                        " '', 'O', 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate()) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' ------------------------------------------------------------------
        End If
        ' ============================================================================================================

        Return True
    End Function
#End Region

#End Region

#Region " Item Master Support Functions "
    Public Function SaveItemMaster(ByVal strProductID As String, ByVal strItemDescr As String, ByVal strItemRef As String, ByVal strSizeGroupID As String, ByRef strItemID As String, ByRef strSaveMessage As String, Optional ByVal strPRouteID As String = "") As Boolean
        Dim strNewItemID, strItemNo, strProdAbbrv, strUnitID, strTnAID As String
        Dim ds00 As DataSet

        ' --- If User has rights ----------------------------------------------
        If Not CommonFxn.GetOption("301061001") Then
            strSaveMessage = "You do not have rights to add an Item!"
            Return False
        End If
        ' ---------------------------------------------------------------------

        ' -- Server-side Validations ------------------------------------------
        ' Not Blank
        If Trim(strItemDescr) = "" Then
            strSaveMessage = "Item Description cannot be blank!"
            Return False
        End If

        ' Unique
        strQry = " Select pRowID From ItemMst " & _
            " Where pRowID <> '" & strItemID & "' " & _
            " And IntroCode = '" & Replace(Trim(strItemRef), "'", "''") & "' "
        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~16")) > 0 Then
            strQry &= " And ItemDescr = '" & Replace(Trim(strItemDescr), "'", "''") & "' "
        End If
        ds00 = CommonFxn.GetData(strQry)

        If ds00.Tables(0).Rows.Count > 0 Then
            strItemID = ds00.Tables(0).Rows(0).Item("pRowID")
            strSaveMessage = "Item already exists."
            Return True
        End If

        ' Prodcut Prefix
        strQry = " Select ISNULL(gdProd.Abbrv,'__')Abbrv, ISNULL(gdProd.numVal3,0) As IsSize, ISNULL(gdProd.Chrval1,'') As UnitID, ISNULL(GenC.ProuteID,'') As TnAID" & _
            " From GenMst gdProd " & _
            " Left outer join GenMst GenSC On GenSC.pGenRowID = gdProd.ChrVal3 And GenSC.GenID ='020' " & _
            " Left outer join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID ='015' " & _
            " Where gdProd.GenID = '035' And gdProd.pGenRowID = '" & strProductID & "' "
        ds00 = CommonFxn.GetData(strQry)
        If ds00.Tables(0).Rows.Count < 1 Then
            strSaveMessage = "Product does not exist!"
            Return False
        End If

        strProdAbbrv = ds00.Tables(0).Rows(0).Item("Abbrv")
        strUnitID = ds00.Tables(0).Rows(0).Item("UnitId")

        ' Size Group
        If ds00.Tables(0).Rows(0).Item("IsSize") > 0 Then
            If Trim(strSizeGroupID) = "" Then
                strSaveMessage = "Size Group is not defined!"
                Return False
            End If
        Else : strSizeGroupID = ""
        End If
        ' ---------------------------------------------------------------------
        If strPRouteID <> "" Then
            strTnAID = strPRouteID
        Else
            If ds00.Tables(0).Rows(0).Item("TnAID") <> "" Then
                strTnAID = Trim(ds00.Tables(0).Rows(0).Item("TnAID"))
            Else
                strTnAID = GetDefaultTnAID()
            End If
        End If
        ' --- Connect to Database ---------------------------------------------
        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            strSaveMessage = "Could not connect to database, please Contact Administrator !"
            Return False
        End If
        ' ---------------------------------------------------------------------

        ' --- Generate IDs ----------------------------------------------------
        strProdAbbrv = Mid(UCase(Trim(strProdAbbrv) & "__"), 1, 2)
        strItemNo = CommonFxn.GenerateNewCode("ItemMst", "ItemNo", Mid(UCase(Trim(strProdAbbrv)), 1, 2))
        strNewItemID = CommonFxn.GenerateNewID("ItemMst")
        ' ---------------------------------------------------------------------

        ' --- Insert Item ------------------------------------------------------
        strQry = "Insert into ItemMst (pRowID, LocID, ItemNo, ProdID, SizeGroupID, ItemDescr, TnAID, UnitID, " & _
            " IntroCode, IntroBy, Status, recDirty, recEnable, recUser) " & _
            " Values ( '" & strNewItemID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
            " '" & strItemNo & "', '" & Trim(strProductID) & "', " & _
            " " & IIf(Trim(strSizeGroupID) = "", "NULL", "'" & Trim(strSizeGroupID) & "'") & ",  " & _
            " '" & Replace(Trim(strItemDescr), "'", "''") & "', " & _
            " " & IIf(Trim(strTnAID) = "", "NULL", "'" & Trim(strTnAID) & "'") & ",  " & _
            " " & IIf(Trim(strUnitID) = "", "NULL", "'" & Trim(strUnitID) & "'") & ",  " & _
            " '" & Replace(Trim(strItemRef), "'", "''") & "', " & _
            " 1, 1, 1, 1, '" & CommonFxn.User.ID & "')"
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            strSaveMessage = "Could not insert Item Master record!"
            Return False
        End If
        ' ---------------------------------------------------------------------
        CommonFxn.ExecuteQuery("Commit Tran")

        strItemID = Trim(strNewItemID)
        strSaveMessage = "Item is saved successfully."
        Return True
    End Function
    Public Function GetDefaultTnAID() As String
        Dim ds00 As DataSet
        Return ""
        ' --- Fetch TnA ID ----------------------------------------------------
        strQry = " SELECT Top 1 pRowID  FROM TnAMasterRoute ORDER by LocID Desc, pRowID Asc "
        ds00 = CommonFxn.GetData(strQry)

        If ds00.Tables(0).Rows.Count > 0 Then
            Return Trim(ds00.Tables(0).Rows(0).Item("pRowID"))
        End If
        ' ---------------------------------------------------------------------

        Return ""
    End Function

#End Region

#Region " Product Offer "
#Region " Update Product Offer Status "
    Public Function SaveProduct_offerStatus(ByVal strPOID As String, ByVal strStatus As String, ByVal strCancelReason As String) As String
        Dim arrIds() As String

        arrIds = strPOID.Split("|")

        If arrIds(0) = strStatus Then Return " Not Required "

        strQry = " Update Product_OfferHdr Set Status = '" & strStatus & "',  recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & arrIds(1) & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            Return "Cannot set status"
        End If

        Return ""
    End Function
#Region " Product Offer Deletion "
    Public Function RemoveProduct_Offer(ByVal strPOID As String) As String
        Dim intCanDelete As Int16
        Dim arrIds() As String
        arrIds = strPOID.Split("|")
        If arrIds(0) <> "00" Then Return "Could not Delete this as already approved"

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        If intCanDelete >= 0 Then
            intCanDelete = IIf(CommonFxn.CheckForeignKey("Product_OfferHdr", "", arrIds(1)), -1, 0)
        End If

        '--------------- PO Item Dtl ---------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete ProductOffer_PriceList Where ProdOfferDtlID IN (Select pRowID From  Product_OfferDtl Where Product_OfferDtl.OfferHdrID = '" & arrIds(1) & "') "
            strQry &= "Delete Product_OfferDtl Where Product_OfferDtl.OfferHdrID = '" & arrIds(1) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, arrIds(1), "Deletion  of Product_OfferDtl ", "Product Offer")
        End If

        '---------------------- PO Item Hdr Comments Log --------
        If intCanDelete >= 0 Then
            strQry = "Delete CommentLog where CommentLog.CommentHdrID " & _
            " in (Select Comment.pRowID From Comment " & _
            "           Inner Join Product_OfferHdr on Product_OfferHdr.pRowID = Comment.ContextID " & _
            "           Where Comment.pRowID = CommentLog.CommentHdrID " & _
            "               And Comment.ContextType = '86' And Product_OfferHdr.pRowID = '" & arrIds(1) & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of CommentLog ", "Purchase Order")
        End If

        '---------------------- PO Item Hdr Comments ------------
        If intCanDelete >= 0 Then
            strQry = "Delete Comment where ContextType = '86' " & _
                "    And Comment.ContextID  = '" & arrIds(1) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, arrIds(1), "Deletion  of Comment ", "Product Offer")
        End If

        '---------------------- PO Item Hdr Enclosures ----------
        If intCanDelete >= 0 Then
            strQry = "Delete Enclosures where ContextType = '86' And ContextID = '" & arrIds(1) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, arrIds(1), "Deletion  of Enclosures ", "Product Offer")
        End If

        ' ---------- POHdr ----------------------------
        If intCanDelete >= 0 Then
            strQry = "delete from  Product_OfferHdr where pRowID = '" & arrIds(1) & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, arrIds(1), "Deletion  of Product_OfferHdr", "Product Offer")
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Item"
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function RemoveProductOfferItem(ByVal strProductOfferID As String, ByVal strProductOfferItemId As String) As String
        Dim intCanDelete As Int16
        intCanDelete = 0
        strQry = " Select Count(*) From Sample_InvoiceDtl " & _
            " Where  refId='" & strProductOfferItemId & "'"
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows(0).Item(0) > 0 Then Return "A Sample of this Item is already invoiced! Cannot delete item(s)"
        intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")

        '---------------------- POItemDtlSizeDtl -----------------------
        If intCanDelete >= 0 Then
            strQry = "Delete from Product_OfferDtl Where pRowID='" & strProductOfferItemId & "' and OfferHdrID='" & strProductOfferID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strProductOfferItemId, "Deletion  of item", "Product Offer")
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Item"
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
#End Region
#End Region
#End Region

#Region " Sample Invoice "
#Region " Update Sample Invoice Status "
    Public Function SaveSample_InvoiceStatus(ByVal strPOID As String, ByVal strStatus As String, ByVal strCancelReason As String) As String
        Dim arrCancelReason() As String
        Dim arrIds() As String
        arrIds = strPOID.Split("|")

        If arrIds(0) = strStatus Then Return " Not Required "

        strQry = " Update Sample_InvoiceHdr Set Status = '" & strStatus & "', "

        If Val(strStatus) = 50 Then
            arrCancelReason = strCancelReason.Split("|")
            If (arrCancelReason.Length < 2) Then ReDim Preserve arrCancelReason(2)
            strQry &= " CancelReasonID = " & IIf(Trim(arrCancelReason(0)) = "", "null", "'" & Trim(arrCancelReason(0)) & "'") & ", " & _
                " CancelReasonDescr = '" & Replace(Trim(arrCancelReason(1)), "'", "''") & "', "
        End If
        strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & arrIds(1) & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            Return "Cannot set status"
        End If

        Return ""
    End Function
#Region " Sample Invoice Deletion "
    Public Function RemoveSample_Invoice(ByVal strPOID As String) As String
        Dim intCanDelete As Int16
        Dim arrIds() As String
        arrIds = strPOID.Split("|")
        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        If intCanDelete >= 0 Then
            intCanDelete = IIf(CommonFxn.CheckForeignKey("Sample_InvoiceHdr", "", arrIds(1)), -1, 0)
        End If

        '--------------- Sample Invoice Item Dtl ------------------
        If intCanDelete >= 0 Then
            strQry = "Delete Sample_InvoiceDtl Where Sample_InvoiceDtl.SampleIncHdrID = '" & arrIds(1) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of Sample_InvoiceDtl ", "Sample Invoice")
        End If




        '---------------------- Sample Invoice Item Hdr Comments ------------
        If intCanDelete >= 0 Then
            strQry = "Delete Comment where ContextType = '86' " & _
                "    And Comment.ContextID  = '" & arrIds(1) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of Comment ", "Sample Invoice")
        End If

        '---------------------- Sample Invoice Item Hdr Enclosures ----------
        If intCanDelete >= 0 Then
            strQry = "Delete Enclosures where ContextType = '86' And ContextID = '" & arrIds(1) & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of Enclosures ", "Sample Invoice")
        End If


        ' ---------- Sample Invoice ----------------------------
        If intCanDelete >= 0 Then
            strQry = "delete from  Sample_InvoiceHdr where pRowID = '" & arrIds(1) & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of Sample_InvoiceHdr", "Sample Invoice")
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Item"
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function

#End Region
#End Region
#End Region

#Region " PO Vendor "
#Region " Update PO Vendor Status "
    Public Function SavePO_VendorStatus(ByVal strPOID As String, ByVal strStatus As String, ByVal strCancelReason As String) As String
        Dim arrCancelReason() As String

        strQry = " Update PO_VendorHdr Set Status = '" & strStatus & "', "

        If Val(strStatus) = 50 Then
            arrCancelReason = strCancelReason.Split("|")
            If (arrCancelReason.Length < 2) Then ReDim Preserve arrCancelReason(2)
            strQry &= " CancelReasonID = " & IIf(Trim(arrCancelReason(0)) = "", "null", "'" & Trim(arrCancelReason(0)) & "'") & ", " & _
                " CancelReasonDescr = '" & Replace(Trim(arrCancelReason(1)), "'", "''") & "', "
        End If
        strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strPOID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            Return "Cannot set status"
        End If

        If Val(strStatus) = 20 Or Val(strStatus) = 50 Or Val(strStatus) = 65 Then
            InsertModLog(IIf(Val(strStatus) = 50, "027", IIf(Val(strStatus) = 20, "029", "028")), strPOID, "PO_VendorHdr", "PO Vendor Status changed to " & IIf(Val(strStatus) = 50, "Cancelled", IIf(Val(strStatus) = 20, "On Hold", "Closed")))
        End If
        Return ""
    End Function
#End Region
#Region " PO Vender Deletion "
    Public Function RemovePO_Vendor(ByVal strPOID As String) As String
        Dim intCanDelete As Int16
        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        If intCanDelete >= 0 Then
            intCanDelete = IIf(CommonFxn.CheckForeignKey("PO_VendorHdr", "", strPOID), -1, 0)
        End If

        '--------------- PO Item Dtl ------------------
        If intCanDelete >= 0 Then
            strQry = "Delete PO_VendorDtl Where PO_VendorDtl.VendorHrdID = '" & strPOID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of PO_VendorDtl ", "PO Vendor")
        End If


        '---------------------- POItemHdr ModLog -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete ModLog Where Convert(int,ModLog.ContextType) > 30 And ContextTable = 'PO_VendorDtl' " & _
                " And ModLog.ContextID " & _
                "   in (Select PO_VendorDtl.pRowID From PO_VendorDtl " & _
                "           Where PO_VendorDtl.pRowID = ModLog.ContextID " & _
                "               And PO_VendorDtl.VendorHrdID = '" & strPOID & "') "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of ModLog ", "PO Vendor")
        End If

        '---------------------- PO Item Hdr Comments ------------
        'If intCanDelete >= 0 Then
        '    strQry = "Delete Comment where ContextType = '86' " & _
        '        "    And Comment.ContextID  = '" & strPOID & "' "
        '    intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of Comment ", "PO Vendor")
        'End If

        '---------------------- PO Item Hdr Enclosures ----------
        'If intCanDelete >= 0 Then
        '    strQry = "Delete Enclosures where ContextType = '86' And ContextID = '" & strPOID & "' "
        '    intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of Enclosures ", "PO Vendor")
        'End If


        '---------------------- PO Hdr ModLog -------------------
        If intCanDelete >= 0 Then
            strQry = "Delete ModLog Where Convert(int,ModLog.ContextType) <= 30 And ContextTable = 'PO_VendorHdr' " & _
                " And ModLog.ContextID = '" & strPOID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of ModLog for POhdr ", "PO Vendor")
        End If


        ' ---------- POHdr ----------------------------
        If intCanDelete >= 0 Then
            strQry = "delete from  PO_VendorHdr where pRowID = '" & strPOID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strPOID, "Deletion  of PO_VendorHdr", "PO Vendor")
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Item"
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function


#End Region
#End Region

#Region " Quality Issue Support FUnction "
    Public Function RemoveQualityIssue(ByVal strQIHdrID As String) As String
        Dim intCanDelete As Int16
        intCanDelete = 0

        ' -- Check Status------------------------------------------------
        strQry = " Select Status FROM QualityIssueHdr " & _
            " Where pRowID = '" & strQIHdrID & "' "
        ds = CommonFxn.GetData(strQry)
        If Val(ds.Tables(0).Rows(0).Item(0)) > 0 Then Return "Quality Issue is resolved and closed! Cannot delete"
        ' ----------------------------------------------------------------

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        If intCanDelete >= 0 Then
            intCanDelete = IIf(CommonFxn.CheckForeignKey("QualityIssueHdr", "", strQIHdrID), -1, 0)
        End If

        ' -- Comments View Log -------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete QualityIssueCommentLogDtl WHERE QualityIssueCommentLogDtl.QualityCommentHdrID " & _
            "   in (Select Comment.pRowID FROM QualityIssueCommentDtl Comment" & _
            "           Where Comment.pRowID = QualityIssueCommentLogDtl.QualityCommentHdrID " & _
            "               And Comment.QualityIssueHdrID = '" & strQIHdrID & "' ) "
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strQIHdrID, "Deletion  of CommentLog for POhdr ", "Purchase Order")
        End If

        ' -- Comments ----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QualityIssueCommentDtl WHERE QualityIssueHdrID = '" & strQIHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- Issue Description View Log ----------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QualityIssueCommentLogDtl WHERE QualityIssueHdrID = '" & strQIHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- Enclosures --------------------------------------------------
        If intCanDelete >= 0 Then
            intCanDelete = IIf(Not DeleteEnclosures("69", strQIHdrID), -1, 0)
        End If

        ' -- PO Details --------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QualityIssuePODtl WHERE QualityIssueHdrID = '" & strQIHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- Item Details ------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QualityIssueItemDtl WHERE QualityIssueHdrID = '" & strQIHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- Team Details ------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QualityIssueTeamDtl WHERE QualityIssueHdrID = '" & strQIHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        ' -- Quality Issue Header ----------------------------------------
        If intCanDelete >= 0 Then
            strQry = "DELETE FROM QualityIssueHdr WHERE pRowID = '" & strQIHdrID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry, strQIHdrID, "Deletion of Quality Issue", "Quality Issue")
        End If
        ' ----------------------------------------------------------------

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete"
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
    Public Function SaveQualityIssueStatus(ByVal strQIHdrID As String, ByVal intStatus As Integer, ByVal strResolution As String) As String
        Dim arrResolution() As String

        ' -- Check Status------------------------------------------------
        strQry = " Select Status FROM QualityIssueHdr " & _
            " Where pRowID = '" & strQIHdrID & "' "
        ds = CommonFxn.GetData(strQry)
        If Val(ds.Tables(0).Rows(0).Item(0)) > 0 And intStatus <> 0 Then
            Return "Quality Issue is already resolved and closed! Cannot Re-Close"
        ElseIf Val(ds.Tables(0).Rows(0).Item(0)) = 0 And intStatus <> 65 Then
            Return "Quality Issue is already open! Cannot Rework"
        End If
        ' ----------------------------------------------------------------


        strQry = " Update QualityIssueHdr Set Status = " & intStatus & ", "

        If intStatus = 65 Then
            arrResolution = strResolution.Split("|")
            strQry &= " StatusCancelID = " & IIf(Trim(arrResolution(0)) = "", "null", "'" & Trim(arrResolution(0)) & "'") & ", " & _
                " StatusCancelDescr = '" & Replace(Trim(arrResolution(1)), "'", "''") & "', " & _
                " StatusDate = getdate(), "
        Else : strQry &= " StatusDate = null, "
        End If
        strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strQIHdrID & "' "

        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return "Cannot set Quality Issue status"

        Return ""
    End Function
#End Region

#Region " PO Tracking Report "
    Public Sub POTracking217_Populate_Shipment_Details(ByRef drPO217 As DataRow)
        Dim iLoop As Integer
        Dim sSql As String
        Dim ds0 As DataSet

        ' == Load Data for PO T n A into Activity Columns ==============================================
        sSql = "SELECT iHdr.pRowID, iDtl.MRApproval, " & _
            " ISNULL(iDtl.ShippedQty, 0) AS ShippedQty, ISNULL(iDtl.ShippedQty * iDtl.NetPrice, 0) AS ShippedValue, " & _
            " ISNULL(iHdr.InvNo,'') AS InvNo, iHdr.InvDt, iHdr.GoodRecDt, iHdr.DcoumentRecDt, " & _
            " iHdr.PaymentDueDt, ISNulL(gdPayTerm.NumVal1, 0) As PaymentLeadDays, iHdr.PayDt, " & _
            " PaymentOverdueDays = (CASE WHEN iHdr.PaymentDueDt is not null AND iHdr.PayDt is null AND DateDiff(dd, iHdr.PaymentDueDt, getdate()) > 0 THEN DateDiff(dd, iHdr.PaymentDueDt, getdate()) ELSE 0 END), " & _
            " ISNULL(vsl.ETD,iHdr.ETD) As InvETD, vsl.ActETD AS SailedOutDate, vsl.ETA, " & _
            " ISNULL(iAwb.AWBNo,'') As AWBNo, iAwb.AWBDate, ISNULL(vsl.VesselDescr,'') As VesselDescr, " & _
            " ContainerNo = (CASE WHEN ISNULL(iHdr.InvContainerNo,'') <> '' THEN ISNULL(iHdr.InvContainerNo,'') ELSE  dbo.GetContainerStringFromInvoice(iHdr.pRowID) END), " & _
            " ISNULL(gdShipVia.MainDescr, '') As ShipViaDs, ISNULL(gdPortL.MainDescr, '') As PortofLoadingDs, ISNULL(gdPortD.MainDescr, '') As PortofDischargeDs, " & _
            " Status = (Case When (vsl.pRowID is not null And vsl.ActETD is not null) Then 'Vessel Sailed Out' " & _
            "       Else (Case When (vsl.pRowID is not null And vsl.ActETD is null) then 'Invoice Loaded' " & _
            "       Else (Case When (iDtl.MRApproval is null) Then 'MR Approval Pending'  " & _
            "       Else (Case When (Ihdr.Status ='20') Then 'Ready' ELSE 'IN-progress' End) End) END) END) " & _
            " From InvoicePODtl iDtl  " & _
            " Left JOIN  InvoiceHdr iHdr ON iHdr.pRowID = iDtl.InvHdrID  " & _
            " Left join GenMst gdShipVia On gdShipVia.pGenRowID = iHdr.ShipVia " & _
            " Left Join GenMst gdPortL On gdPortL.pGenRowID = iHdr.PortofLoading " & _
            " Left Join GenMst gdPortD On gdPortD.pGenRowID = iHdr.PortofDischarge " & _
            " Left Join GenMst gdPayTerm On gdPayTerm.pGenRowID = iHdr.PaymentID  " & _
            " Left JOIN VesselAWBDtl iAwb ON iAwb.pRowID = iHdr.AWBNo " & _
            " Left JOIN VesselHeader vsl ON vsl.pRowID = iAwb.VesselHdrID  " & _
            " Where Idtl.POItemHdrID = '" & drPO217.Item("_H_HdrID") & "' " & _
            " Order by Ihdr.InvDt "
        ds0 = CommonFxn.GetData(sSql)
        If IsNothing(ds0.Tables(0)) OrElse ds0.Tables(0).Rows.Count < 1 Then Exit Sub
        ' ==============================================================================================
        '" 
        ' == Populate Data for PO T n A into Activity Columns ==========================================
        Dim sValue, sInvoiceNo, sInvoiceStatus, sVesselName, sAWBBLNo, sContainerNo, sShipVia, sPortOfLoading, sPortOfDischarge As String
        Dim dtInvoiceDt, dtGoodReceivingDt, dtDocumentReceivingDt, dtAWBBLDt, dtInvoice_ETD, dtSailOutDt, dtETA, dtPaymentDueDt, dtPayDt As Date
        Dim dPaymentLeadDays, dPaymentOverdueDays As Integer

        sInvoiceNo = "" : sInvoiceStatus = "" : sVesselName = "" : sAWBBLNo = "" : sContainerNo = "" : sShipVia = "" : sPortOfLoading = "" : sPortOfDischarge = ""
        dtInvoiceDt = Date.Now.AddYears(20) : dtGoodReceivingDt = dtInvoiceDt : dtDocumentReceivingDt = dtInvoiceDt
        dtAWBBLDt = dtInvoiceDt : dtInvoice_ETD = dtInvoiceDt : dtSailOutDt = dtInvoiceDt : dtETA = dtInvoiceDt : dtPaymentDueDt = dtInvoiceDt : dtPayDt = dtInvoiceDt
        dPaymentLeadDays = 0 : dPaymentOverdueDays = 0

        For iLoop = 0 To ds0.Tables(0).Rows.Count - 1

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("InvNo"))
            If Trim(sValue) <> "" And InStr(sInvoiceNo, sValue) < 1 Then sInvoiceNo &= IIf(sInvoiceNo = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("Status"))
            If Trim(sValue) <> "" And InStr(sInvoiceStatus, sValue) < 1 Then sInvoiceStatus &= IIf(sInvoiceStatus = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("VesselDescr"))
            If Trim(sValue) <> "" And InStr(sVesselName, sValue) < 1 Then sVesselName &= IIf(sVesselName = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("AWBNo"))
            If Trim(sValue) <> "" And InStr(sAWBBLNo, sValue) < 1 Then sAWBBLNo &= IIf(sAWBBLNo = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("ContainerNo"))
            If Trim(sValue) <> "" And InStr(sContainerNo, sValue) < 1 Then sContainerNo &= IIf(sContainerNo = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("ShipViaDs"))
            If Trim(sValue) <> "" And InStr(sShipVia, sValue) < 1 Then sShipVia &= IIf(sShipVia = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("PortofLoadingDs"))
            If Trim(sValue) <> "" And InStr(sPortOfLoading, sValue) < 1 Then sPortOfLoading &= IIf(sPortOfLoading = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("PortofDischargeDs"))
            If Trim(sValue) <> "" And InStr(sPortOfDischarge, sValue) < 1 Then sPortOfDischarge &= IIf(sPortOfDischarge = "", "", ",") & sValue

            '' Payment
            If Val(ds0.Tables(0).Rows(iLoop).Item("PaymentLeadDays")) > dPaymentLeadDays Then dPaymentLeadDays = Val(ds0.Tables(0).Rows(iLoop).Item("PaymentLeadDays"))
            If Val(ds0.Tables(0).Rows(iLoop).Item("PaymentOverdueDays")) > dPaymentOverdueDays Then dPaymentOverdueDays = Val(ds0.Tables(0).Rows(iLoop).Item("PaymentOverdueDays"))

            '' Dates
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("InvDt")) AndAlso CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("InvDt"), dtInvoiceDt) > 0 Then
                dtInvoiceDt = ds0.Tables(0).Rows(iLoop).Item("InvDt")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("GoodRecDt")) AndAlso CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("GoodRecDt"), dtGoodReceivingDt) > 0 Then
                dtGoodReceivingDt = ds0.Tables(0).Rows(iLoop).Item("GoodRecDt")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("DcoumentRecDt")) AndAlso CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("DcoumentRecDt"), dtDocumentReceivingDt) > 0 Then
                dtDocumentReceivingDt = ds0.Tables(0).Rows(iLoop).Item("DcoumentRecDt")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("AWBDate")) AndAlso CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("AWBDate"), dtAWBBLDt) > 0 Then
                dtAWBBLDt = ds0.Tables(0).Rows(iLoop).Item("AWBDate")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("InvETD")) AndAlso CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("InvETD"), dtInvoice_ETD) > 0 Then
                dtInvoice_ETD = ds0.Tables(0).Rows(iLoop).Item("InvETD")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("SailedOutDate")) AndAlso CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("SailedOutDate"), dtSailOutDt) > 0 Then
                dtSailOutDt = ds0.Tables(0).Rows(iLoop).Item("SailedOutDate")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("ETA")) AndAlso CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("ETA"), dtETA) > 0 Then
                dtETA = ds0.Tables(0).Rows(iLoop).Item("ETA")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("PaymentDueDt")) AndAlso CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("PaymentDueDt"), dtPaymentDueDt) > 0 Then
                dtPaymentDueDt = ds0.Tables(0).Rows(iLoop).Item("PaymentDueDt")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("PayDt")) AndAlso CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("PayDt"), dtPayDt) > 0 Then
                dtPayDt = ds0.Tables(0).Rows(iLoop).Item("PayDt")
            End If
        Next

        drPO217.Item("Invoice_No") = sInvoiceNo
        If dtInvoiceDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_Date") = dtInvoiceDt
        If dtGoodReceivingDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_GoodReceiving_Date") = dtGoodReceivingDt
        If dtDocumentReceivingDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_DocumentReceiving_Date") = dtDocumentReceivingDt

        drPO217.Item("Invoice_Vessel_Name") = sVesselName
        drPO217.Item("Invoice_Vessel_Container_No") = sContainerNo
        drPO217.Item("Invoice_AWB_BL_No") = sAWBBLNo
        If dtAWBBLDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_AWB_BL_Date") = dtAWBBLDt
        If dtInvoice_ETD.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_ETD") = dtInvoice_ETD
        If dtSailOutDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_SailOut_Date") = dtSailOutDt
        If dtETA.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_Vessel_ETA") = dtETA
        drPO217.Item("Invoice_Status") = sPortOfDischarge

        drPO217.Item("Invoice_Ship_Via") = sInvoiceStatus
        drPO217.Item("Invoice_Port_Of_Loading") = sShipVia
        drPO217.Item("Invoice_Port_Of_Discharge") = sPortOfLoading

        drPO217.Item("Invoice_Payment_Lead_Days") = dPaymentLeadDays
        If dtPaymentDueDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_Payment_Due_Date") = dtPaymentDueDt
        drPO217.Item("Invoice_Payment_Overdue_Days") = dPaymentOverdueDays
        If dtPayDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_Payment_Date") = dtPayDt
        ' ==============================================================================================

    End Sub

    Public Sub POTracking217_Populate_PO_TnA(ByRef drPO217 As DataRow, ByVal sSelectedActivityList As String, ByVal dtUserColumnName As DataTable, ByVal iTargetDate As Integer)
        Dim intColLoop, intDays, intActivityType As Integer
        Dim sSql, strActivityID, strColorConfig As String
        Dim dtTarget As Date
        Dim dt0 As DataTable

        ' == Load Data for PO T n A into Activity Columns ==============================================
        sSql = "Select POTnA.ActivityID, gdAct.numVal3 as ActivityType, gdAct.numVal6 as ActivityStage, ISNULL(gdAct.chrVal2,'') As ColorConfig, " & _
                " ISNULL(POTnA.pRowID,'') As POTnARowID, getdate() as sysDt, POTnA.ActualDt, POTnA.StartActualDt, " & _
                " Convert(int, PoTnA.JointResponsibilityID) As JointResponsibilityID, " & _
                " POTnA.EstimatedDt, POTnA.StartEstimatedDt, POTnA.PlanDt, POTnA.SubTeamMemberID, ISNULL(sd.UserName,'') As SubTeamMemberName, "

        If dtUserColumnName.Select("Substring(FieldName,1,4)='TRC_'").Length > 0 Then
            sSql &= " TargetRevisionCount = ISNULL((SELECT COUNT(*) FROM POTnATargetRevision POTnAHistory Where POTnAHistory.POTnAID = POTnA.pRowID AND POTnAHistory.recStatus = 0),0), "
        Else : sSql &= " 0 As TargetRevisionCount, "
        End If

        If dtUserColumnName.Select("Substring(FieldName,1,4)='TRL_'").Length > 0 Then
            sSql &= " [dbo].[POTnARevisionLog] (POTnA.pRowID,0) As TargetRevisionLog, "
        Else : sSql &= " 0 As TargetRevisionLog, "
        End If

        If dtUserColumnName.Select("Substring(FieldName,1,4)='AFC_'").Length > 0 Then
            sSql &= " ActivityFailedCount = ISNULL((SELECT COUNT(*) FROM POTnATargetRevision POTnAHistory Where POTnAHistory.POTnAID = POTnA.pRowID AND POTnAHistory.recStatus = 1),0), "
        Else : sSql &= " 0 As ActivityFailedCount, "
        End If
        If dtUserColumnName.Select("Substring(FieldName,1,4)='AFL_'").Length > 0 Then
            sSql &= " [dbo].[POTnARevisionLog] (POTnA.pRowID,1) As ActivityFailedLog, "
        Else : sSql &= " 0 As ActivityFailedLog, "
        End If

        sSql &= " ISNULL(POTnA.ProdQty,0) As ProdQty, ISNULL(POTna.Remarks,'') As Remarks " & _
            " From POTnA " & _
            " Inner Join GenMst gdAct on gdAct.GenID = '045' And gdAct.recEnable = 1 And gdAct.pGenRowID = POTnA.ActivityID " & _
            " Left Join SubTeamDetail sd on sd.pRowID = POTnA.SubTeamMemberID " & _
            " Where POTnA.POItemDtlRowID = '" & drPO217.Item("_H_DtlID") & "' "
        If Trim(sSelectedActivityList) <> "" Then
            sSql &= " And POTnA.ActivityID in (" & Trim(sSelectedActivityList) & ")"
        Else : sSql &= " And POTnA.ActivityID like 'SYS%' "
        End If
        ds = CommonFxn.GetData(sSql)
        dt0 = ds.Tables(0)
        ' ==============================================================================================

        ' == Populate Data for PO T n A into Activity Columns ==========================================
        For intColLoop = 0 To dt0.Rows.Count - 1
            intActivityType = Val(dt0.Rows(intColLoop).Item("ActivityType"))
            strActivityID = Trim(dt0.Rows(intColLoop).Item("ActivityID"))
            strColorConfig = Trim(dt0.Rows(intColLoop).Item("ColorConfig"))
            If Trim(strColorConfig) = "" Then strColorConfig = Trim(CommonFxn.Company.Company.Item("DelayDaysCriteria"))

            If dtUserColumnName.Select("( FieldName = 'INSPDT_" & strActivityID & "' Or FieldName = 'INSPSTAT_" & strActivityID & "')").Length > 0 Then
                sSql = "Select TOP 1 QRHdr.InspectionDt, ISNULL(sysStatus.MainDescr,'') As InspectionStatus  " & _
                    " From QRPOItemDtl QRItem " & _
                    " Inner Join QRPOItemHdr on QRPOItemHdr.pRowID = QRItem.QRPOItemHdrID " & _
                    " Inner Join QRFeedbackHdr QRHdr on QRHdr.pRowID = QRPOItemHdr.QRHdrID " & _
                    " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                    " Where QRItem.POItemDtlRowID = '" & drPO217.Item("_H_DtlID") & "' " & _
                    "       AND QRHdr.ActivityID = '" & Trim(strActivityID) & "' " & _
                    " ORDER BY QRHdr.InspectionDt Desc "
                ds = CommonFxn.GetData(sSql)
                If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    If Not IsDBNull(ds.Tables(0).Rows(0).Item("InspectionDt")) Then drPO217.Item("INSPDT_" & strActivityID) = ds.Tables(0).Rows(0).Item("InspectionDt")
                    drPO217.Item("INSPSTAT_" & strActivityID) = Trim(ds.Tables(0).Rows(0).Item("InspectionStatus"))
                End If
            End If

            Try

                ' -- TnA Row ID & Remarks --------------------------------
                drPO217.Item("_h_POTnA_RowID" & strActivityID) = dt0.Rows(intColLoop).Item("POTnARowID")
                drPO217.Item("STM_" & strActivityID) = dt0.Rows(intColLoop).Item("SubTeamMemberName")
                drPO217.Item("_h_STMID_" & strActivityID) = dt0.Rows(intColLoop).Item("SubTeamMemberID")
                drPO217.Item("TRC_" & strActivityID) = Val(dt0.Rows(intColLoop).Item("TargetRevisionCount"))
                drPO217.Item("TRL_" & strActivityID) = Replace(Trim(dt0.Rows(intColLoop).Item("TargetRevisionLog")), ")SEP(", "<br />")
                drPO217.Item("AFC_" & strActivityID) = Val(dt0.Rows(intColLoop).Item("ActivityFailedCount"))
                drPO217.Item("AFL_" & strActivityID) = Replace(Trim(dt0.Rows(intColLoop).Item("ActivityFailedLog")), ")SEP(", "<br />")
                drPO217.Item("Remarks_" & strActivityID) = dt0.Rows(intColLoop).Item("Remarks")
                drPO217.Item("_h_POTnA_JointResponsibilityID_" & strActivityID) = dt0.Rows(intColLoop).Item("JointResponsibilityID")
                drPO217.Item("_h_POTnA_ActivityType_" & strActivityID) = intActivityType
                drPO217.Item("_h_POTnA_ActivityStage_" & strActivityID) = dt0.Rows(intColLoop).Item("ActivityStage")

                ' --------------------------------------------------------

                ' -- Target Data -----------------------------------------
                If Not IsDBNull(dt0.Rows(intColLoop).Item("EstimatedDt")) Then
                    drPO217.Item("TGT_" & strActivityID) = dt0.Rows(intColLoop).Item("EstimatedDt")
                End If

                If Not IsDBNull(dt0.Rows(intColLoop).Item("PlanDt")) Then
                    drPO217.Item("PLN_" & strActivityID) = dt0.Rows(intColLoop).Item("PlanDt")
                End If
                ' --------------------------------------------------------

                ' -- Actual Date, Status, & Color Code -------------------
                '' Identify Target Date or Plan Date
                If InStr("__2__3__", "_" & Format(intActivityType, "0") & "_") < 1 Then
                    If iTargetDate > 0 And Not IsDBNull(dt0.Rows(intColLoop).Item("PlanDt")) Then
                        dtTarget = dt0.Rows(intColLoop).Item("PlanDt")
                    ElseIf iTargetDate <> 1 Then
                        dtTarget = dt0.Rows(intColLoop).Item("EstimatedDt")
                    Else : dtTarget = Date.Now.AddYears(20)
                    End If
                Else : dtTarget = dt0.Rows(intColLoop).Item("EstimatedDt")
                End If

                '' Compute Days, Status and Color Code
                If Not IsDBNull(dt0.Rows(intColLoop).Item("ActualDt")) Then       ' Completed
                    drPO217.Item("ACT_" & strActivityID) = dt0.Rows(intColLoop).Item("ActualDt")

                    intDays = 0
                    If dtTarget.Year - Date.Now.Year < 10 Then intDays = DateDiff(DateInterval.Day, dtTarget, dt0.Rows(intColLoop).Item("ActualDt"))
                    If intDays > 0 Then
                        drPO217.Item("STT_" & strActivityID) = "Completed but Delayed"
                        'drPO217.Item("DAY_" & strActivityID) = intDays
                        'drPO217.Item("_h_ACT_COLOR_STAT_" & strActivityID) = FrontObject.DelayDaysToColorConfig(intDays, strColorConfig)
                    Else
                        drPO217.Item("STT_" & strActivityID) = "Completed"
                    End If

                Else                                                                                ' Pending
                    intDays = 0
                    If dtTarget.Year - Date.Now.Year < 10 Then intDays = DateDiff(DateInterval.Day, dtTarget, dt0.Rows(intColLoop).Item("sysDt"))
                    If intDays > 0 Then
                        drPO217.Item("STT_" & strActivityID) = "Delayed"
                        If InStr("__2__3__", "_" & Format(intActivityType, "0") & "_") < 1 Or Not IsDBNull(dt0.Rows(intColLoop).Item("StartActualDt")) Then
                            drPO217.Item("DAY_" & strActivityID) = intDays
                            drPO217.Item("_h_TGT_COLOR_STAT_" & strActivityID) = FrontObject.DelayDaysToColorConfig(intDays, strColorConfig)
                        End If
                    Else
                        drPO217.Item("STT_" & strActivityID) = "In Progress"
                    End If
                End If
                ' --------------------------------------------------------

                If InStr("__2__3__", "_" & Format(intActivityType, "0") & "_") > 0 Then
                    ' -- Start Target Date -----------------------------------
                    If Not IsDBNull(dt0.Rows(intColLoop).Item("StartEstimatedDt")) Then
                        drPO217.Item("StartTGT_" & strActivityID) = dt0.Rows(intColLoop).Item("StartEstimatedDt")
                    End If
                    ' --------------------------------------------------------

                    ' -- Start Actual Data, Status, & Color Code -------------
                    '' Identify Target Date or Plan Date
                    If iTargetDate > 0 And Not IsDBNull(dt0.Rows(intColLoop).Item("PlanDt")) Then
                        dtTarget = dt0.Rows(intColLoop).Item("PlanDt")
                    ElseIf iTargetDate <> 1 Then
                        dtTarget = dt0.Rows(intColLoop).Item("StartEstimatedDt")
                    Else : dtTarget = Date.Now.AddYears(20)
                    End If

                    '' Compute Days, Status and Color Code
                    If Not IsDBNull(dt0.Rows(intColLoop).Item("StartActualDt")) Then
                        drPO217.Item("StartACT_" & strActivityID) = dt0.Rows(intColLoop).Item("StartActualDt")

                        intDays = 0
                        If dtTarget.Year - Date.Now.Year < 10 Then intDays = DateDiff(DateInterval.Day, dtTarget, dt0.Rows(intColLoop).Item("StartActualDt"))
                        If intDays > 0 Then
                            'drPO217.Item("DAYS_" & strActivityID) = intDays
                            'drPO217.Item("_h_StartACT_COLOR_STAT_" & strActivityID) = FrontObject.DelayDaysToColorConfig(intDays, strColorConfig)
                        End If
                    Else
                        intDays = 0
                        If dtTarget.Year - Date.Now.Year < 10 Then intDays = DateDiff(DateInterval.Day, dtTarget, dt0.Rows(intColLoop).Item("sysDt"))
                        If intDays > 0 Then
                            drPO217.Item("DAYS_" & strActivityID) = intDays
                            drPO217.Item("_h_StartTGT_COLOR_STAT_" & strActivityID) = FrontObject.DelayDaysToColorConfig(intDays, strColorConfig)
                        End If
                    End If
                    ' --------------------------------------------------------

                    ' -- Production Qty Till Date ----------------------------
                    If intActivityType = 3 Then
                        drPO217.Item("ProdQty_" & strActivityID) = dt0.Rows(intColLoop).Item("ProdQty")
                    End If
                    ' --------------------------------------------------------

                End If

            Catch ex As Exception
            End Try

        Next
        ' ==============================================================================================

    End Sub

    Public Function GetActivityCriteriaFilter(ByVal sActivityCriteriaList As String, ByVal sOuterQuery As String, Optional ByVal iTargetDate As Integer = 0) As String
        Dim intLoop, isAny, intComboID, iVal, iActivityType As Integer
        Dim strQry, strClause, strValue, sTarget, arr(), arrActID(), arrCriteriaComboID(), arrDayValue() As String

        '' ------ Extract Parameters ---------------------------------------------------
        arr = sActivityCriteriaList.Split("~")
        If Trim(arr(0)) = "" Then Return ""

        arrActID = arr(0).Split(",")

        strValue = ""
        If arr.Length > 1 Then strValue = arr(1)
        arrCriteriaComboID = strValue.Split(",")
        If arrCriteriaComboID.Length < arrActID.Length Then ReDim Preserve arrCriteriaComboID(arrActID.Length - 1)

        strValue = ""
        If arr.Length > 2 Then strValue = arr(2)
        arrDayValue = strValue.Split(",")
        If arrDayValue.Length < arrActID.Length Then ReDim Preserve arrDayValue(arrActID.Length - 1)

        isAny = 0
        If arr.Length > 3 Then If Val(arr(3)) > 0 Then isAny = 1
        '' -----------------------------------------------------------------------------

        '' ------ Build Where Clause ---------------------------------------------------
        strQry = ""
        For intLoop = 0 To arrActID.Length - 1
            If Trim(arrActID(intLoop)) = "" Then Continue For

            iActivityType = Val(FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrActID(intLoop)) & "'", "numVal3"))
            intComboID = Val(arrCriteriaComboID(intLoop))
            iVal = (intComboID Mod 10)

            strValue = IIf((intComboID / 10) < 1, "", "Start")

            strClause = " TnA.ActivityID = '" & Trim(arrActID(intLoop)) & "' "

            '' Identify Target Date or Plan Date
            sTarget = "TnA." & strValue & "EstimatedDt"
            If (InStr("__2__3__", "_" & Format(iActivityType, "0") & "_") > 0 And (intComboID / 10) > 0) _
                    Or (InStr("__2__3__", "_" & Format(iActivityType, "0") & "_") < 1 And (intComboID / 10) < 1) Then
                sTarget = IIf(iTargetDate > 1, "ISNULL(TnA.PlanDt,TnA." & strValue & "EstimatedDt)", IIf(iTargetDate > 0, "TnA.PlanDt", "TnA." & strValue & "EstimatedDt"))
                If iVal < 5 And iTargetDate = 1 Then strClause &= " AND TnA.PlanDt is not null "
            End If


            If iVal < 5 Then
                strClause &= " AND TnA." & strValue & "ActualDt is null "
                If (iActivityType = 2 Or iActivityType = 3) And (intComboID / 10) < 1 Then strClause &= " AND TnA.StartActualDt is not null "


                If iVal = 2 Or iVal = 4 Then
                    strClause &= " AND DATEDIFF(dd," & sTarget & ", dbo.CDate(getdate())) " _
                        & IIf(iVal = 2, " <= ", " >= ") & Val(arrDayValue(intLoop)) & " "
                End If
            Else
                strClause &= " AND TnA." & strValue & "ActualDt is not null "
                If iVal = 8 Then
                    strClause &= " AND DATEDIFF(dd, " & sTarget & ", TnA." & strValue & "ActualDt) >= " & Val(arrDayValue(intLoop)) & " "
                End If
            End If
            If isAny > 0 Then
                strQry &= IIf(Trim(strQry) = "", "", " OR ") & " (" & strClause & ") "
            Else
                strQry &= "AND " & Replace(sOuterQuery, "##WHERE##", " AND " & strClause & "")
            End If
        Next
        '' -----------------------------------------------------------------------------
        If isAny > 0 And Trim(strQry) <> "" Then
            strQry = "AND " & Replace(sOuterQuery, "##WHERE##", " AND (" & strQry & ")")
        End If
        Return strQry
    End Function

    Public Function GetActivityCriteriaFilterDescr(ByVal sActivityCriteriaList As String) As String
        Dim intLoop, intComboID As Integer
        Dim strRtnValue, strValue, arr(), arrActID(), arrCriteriaComboID(), arrDayValue() As String
        Dim ds As DataSet
        '' ------ Extract Parameters ---------------------------------------------------
        arr = sActivityCriteriaList.Split("~")
        If Trim(arr(0)) = "" Then Return ""

        arrActID = arr(0).Split(",")

        strValue = ""
        If arr.Length > 1 Then strValue = arr(1)
        arrCriteriaComboID = strValue.Split(",")
        If arrCriteriaComboID.Length < arrActID.Length Then ReDim Preserve arrCriteriaComboID(arrActID.Length - 1)

        strValue = ""
        If arr.Length > 2 Then strValue = arr(2)
        arrDayValue = strValue.Split(",")
        If arrDayValue.Length < arrActID.Length Then ReDim Preserve arrDayValue(arrActID.Length - 1)
        '' -----------------------------------------------------------------------------

        '' ------ Build Where Clause ---------------------------------------------------
        strRtnValue = ""
        For intLoop = 0 To arrActID.Length - 1
            If Trim(arrActID(intLoop)) = "" Then Continue For
            strValue = "SELECT (CASE WHEN ISNULL(Abbrv,'') <> '' THEN ISNULL(Abbrv,'') ELSE ISNULL(MainDescr,'') END) As ActivityDescr, numVal3 As ActivityType " & _
                " FROM GenMst Where pGenRowID = '" & Trim(arrActID(intLoop)) & "'  "
            ds = CommonFxn.GetData(strValue)
            If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then Continue For
            strRtnValue &= IIf(Trim(strRtnValue) <> "", ", ", "") & Trim(ds.Tables(0).Rows(0).Item("ActivityDescr"))


            strValue = ""
            If Val(ds.Tables(0).Rows(0).Item("ActivityType")) = 2 Then    ' Submission
                strValue = "|Approval Pending|Approval Due In||Approval Overdue by|||Approved|Approval Delayed by" & _
                     "|||Submission Pending|Submission Due In||Submission Overdue by|||Submitted|Submission Delayed by"
            ElseIf Val(ds.Tables(0).Rows(0).Item("ActivityType")) = 3 Then      ' Production
                strValue = "|Pending to Complete|Completion Due In||Completion Overdue by|||Completed|Completion Delayed by" & _
                     "|||Pending to Start|Start Due In||Start Overdue by|||Started|Start Delayed by"
            Else : strValue = "|Pending|Due In||Overdue by|||Completed|Delayed by"
            End If

            intComboID = Val(arrCriteriaComboID(intLoop))
            arr = Split(strValue, "|")
            If intComboID > 0 AndAlso intComboID < arr.Length Then strRtnValue &= " " & Trim(arr(intComboID))

            If Val(arrDayValue(intLoop)) > 0 Then strRtnValue &= " " & Val(arrDayValue(intLoop)) & " days "
        Next
        '' -----------------------------------------------------------------------------
        Return strRtnValue
    End Function
#End Region

    Public Function NotApplicableTna(ByVal strQRHdrID As String) As Boolean
        Dim strTemp, arrTemp(), arrVal(), strQry As String
        strTemp = Trim(strQRHdrID)
        If Trim(strTemp) = "" Then Return False
        arrTemp = Split(strTemp, "~")
        For i = 0 To arrTemp.Length - 1
            arrVal = Split(arrTemp(i), "|")
            strQry = "Update POTnA Set Actualdt= (Select InspectionDt from QRFeedbackhdr Where pRowID ='" & arrVal(0) & "'),Remarks='" & arrVal(1) & "'" & _
                       "Where POItemDtlRowID in (Select POItemDtlRowID from QRPOItemDtl Where QRHdrID ='" & arrVal(0) & "')" & _
                      "and ActivityID =  (Select ActivityID from QRFeedbackhdr Where pRowID ='" & arrVal(0) & "') "

            strTemp = CommonFxn.ExecuteQuery(strQry)
        Next
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        Return True
    End Function
End Class
