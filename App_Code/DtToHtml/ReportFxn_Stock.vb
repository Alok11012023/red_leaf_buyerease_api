Partial Public Class ReportFxn

#Region " 076 - Generate - Stock Statement "
    Public Function StockStatement076() As DataTable
        Dim strSql, strSelect, strJoin, strValue, strValue1 As String

        strReportName = "Stock Statement"

        strSql = "" : strSelect = "" : strJoin = "" : strValue = "" : strValue1 = ""
        ' == If Columns are Picked to VIEW =============================================================
        ' -- Product ---------------------------------------------
        If dtUserColumnName.Select("FieldName='Product_'").Length > 0 Then
            strSelect &= " ISNULL(gdProd.MainDescr,'') As Product_, "
            strJoin &= "Left Join GenMst gdProd On gdProd.GenID = '035' And gdProd.pGenRowID = itm.ProdID "
        Else : strSelect &= " Convert(varchar(100),'') As Product_, "
        End If
        ' -- End - Product ---------------------------------------

        ' -- Rate ------------------------------------------------
        If dtUserColumnName.Select("FieldName='Rate'").Length > 0 Then
            strSelect &= " ISNULL(cDtl.Rate,0) As Rate, "
        Else : strSelect &= " Convert(money,0) As Rate, "
        End If
        ' -- End - Rate ------------------------------------------

        ' -- Unit ------------------------------------------------
        If dtUserColumnName.Select("FieldName='Unit_of_Qty'").Length > 0 Then
            strSelect &= " Unit_of_Qty = (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End), "
            strJoin &= "Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = itm.UnitID "
        Else : strSelect &= " Convert(varchar(100),'') As Unit_of_Qty, "
        End If
        ' -- End - Unit ------------------------------------------

        ' -- Color -----------------------------------------------
        If dtUserColumnName.Select("FieldName='Color_'").Length > 0 Then
            strSelect &= " ISNULL(gdColor.MainDescr,'') As Color_, "
            strJoin &= "Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = cDtl.ColorID "
        Else : strSelect &= " Convert(varchar(100),'') As Color_, "
        End If
        ' -- End - Color -----------------------------------------

        ' -- Expiry Date -----------------------------------------
        If dtUserColumnName.Select("FieldName='Expiry_Date'").Length > 0 Then
            strSelect &= " cDtl.ExpiryDt As Expiry_Date, "
        Else : strSelect &= " Convert(datetime,null) As Expiry_Date, "
        End If
        ' -- End - Size ------------------------------------------

        ' -- Size ------------------------------------------------
        If dtUserColumnName.Select("FieldName='Size_'").Length > 0 Then
            strSelect &= " ISNULL(gdSize.SizeGroupDescr,'') As Size_, "
            strJoin &= "Left Join GenSizeGroupMst gdSize on gdSize.pRowID = cDtl.SizeID "
        Else : strSelect &= " Convert(varchar(100),'') As Size_, "
        End If
        ' -- End - Size ------------------------------------------

        ' -- Challan Ref -----------------------------------------
        If dtUserColumnName.Select("FieldName='Challan_Reference'").Length > 0 Then
            strSelect &= "  Convert(varchar(100), Case Convert(int, cHdr.TrxType) " & _
                "           When 11 Then 'Vendor Challan No. ' + cHdr.ChallanRefNo " & _
                "                           + (Case When cHdr.ChallanRefDt is null Then '' Else ' dated '+ Convert(varchar,cHdr.ChallanRefDt,3) End) " & _
                "		    When 12 Then 'Customer PO No. ' + (Case When ISNULL(ProdHdr.BuyerPONo,'') <> '' Then ISNULL(ProdHdr.BuyerPONo,'') " & _
                "                  								    When ISNULL(ProdHdr.IIPONo,'') <> '' Then ISNULL(ProdHdr.IIPONo,'') " & _
                "                   									   Else '' End) " & _
                "                           + (Case When ISNULL(ProdHdr.BuyerPODt,ProdHdr.ReciptDate) is null Then '' Else ' dated '+ Convert(varchar,ISNULL(ProdHdr.BuyerPODt,ProdHdr.ReciptDate),3) End) " & _
                "		    When 26 Then 'Receipt Challan No. '+ISNULL(cRecvRef.ChallanNo,'') " & _
                "                           + (Case When cRecvRef.StockDt is null Then '' Else ' dated '+ Convert(varchar,cRecvRef.StockDt,3) End) " & _
                "		    When 31 Then 'Issue Challan No. '+ISNULL(cIssueRef.ChallanNo,'') " & _
                "                           + (Case When cIssueRef.StockDt is null Then '' Else ' dated '+ Convert(varchar,cIssueRef.StockDt,3) End) " & _
                "		    When 36 Then 'Receipt Challan No. '+ISNULL(cRtnHdr.ChallanNo,'') " & _
                "                           + (Case When cRecvRef.StockDt is null Then '' Else ' dated '+ Convert(varchar,cRtnHdr.StockDt,3) End) " & _
                "		    When 46 Then 'Invoice No. '+ISNULL(iHdrRef.InvNo,'') " & _
                "                           + (Case When iHdrRef.InvDt is null Then '' Else ' dated '+ Convert(varchar,iHdrRef.InvDt,3) End) " & _
                "        Else '' End) As Challan_Reference, "
            strJoin &= "Left Join ChallanHdr cIssueRef on Convert(int, cIssueRef.TrxType) = 26 And Convert(int, cHdr.TrxType) = 31 And cIssueRef.pRowID = cHdr.ChallanRefID " & _
                " Left Join ChallanHdr cRecvRef on Convert(int, cRecvRef.TrxType) = 31 And Convert(int, cHdr.TrxType) = 26 And cRecvRef.ChallanRefID = cHdr.pRowID " & _
                " Left Join InvoiceHdr iHdrRef on iHdrRef.pRowID = cHdr.InvoiceRefID " & _
                " " & _
                " Left Join ChallanDtl cRtnDtl On cRtnDtl.pRowID = cDtl.ChallanDtlID " & _
                " Left Join ChallanHdr cRtnHdr On Convert(int, cRtnHdr.TrxType) = 11 And cRtnHdr.pRowID = cRtnDtl.ChallanHdrID " & _
                " " & _
                " Left Join POItemDtl ProdItemDtl On ProdItemDtl.pRowID = cDtl.POItemDtlID " & _
                " Left Join POItemHdr ProdItemHdr On ProdItemHdr.pRowID = ProdItemDtl.POItemHdrID " & _
                " Left Join POHdr ProdHdr On ProdHdr.pRowID = ProdItemHdr.POID "

        Else : strSelect &= " Convert(varchar(100),'') As Challan_Reference, "
        End If
        ' -- End - Challan Ref -----------------------------------

        ' -- Comments --------------------------------------------
        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strSelect &= "Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where c1.ContextType = '36' And c1.ContextID = cHdr.pRowID " & _
                    "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') /* Not Read */ " & _
                    "       ) ) + ' of ' + " & _
                    " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where c1.ContextType = '36' And c1.ContextID = cHdr.pRowID)) " & _
                    "       + ' Unread' as Comments_, "
        Else : strSelect &= " Convert(varchar(20),'') As Comments_, "
        End If
        ' -- End - Comments --------------------------------------

        ' -- Enclosures ------------------------------------------
        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then
            strSelect &= "Convert(varchar(20),(Select Count(*) From Enclosures e1 " & _
                "                           Where e1.ContextType = '36' And e1.ContextID = cHdr.pRowID) ) " & _
                "                   + ' Enclosure(s)' as Enclosures_, "
        Else : strSelect &= " Convert(varchar(20),'') As Enclosures_, "
        End If
        ' -- End - Enclosures ------------------------------------
        ' ==============================================================================================

        ' == Base Query ================================================================================
        strSql = " Select cHdr.TrxType As _h_TrxType, cHdr.pRowID As _h_ChallanHdrID, cDtl.pRowID As _h_ChallanDtlID, " & _
            " Status_ = (Case cHdr.Status When 20 Then 'Ready' When 50 Then 'Cancelled' When 70 Then 'Approved' Else 'In-progress' End), " & _
            " cHdr.ChallanNo As Challan_No, cHdr.TrxDt As Transaction_Date, ISNULL(cDtl.StockDt,cHdr.StockDt) As Effective_Stock_Date, " & _
            " ISNULL(gdStore.MainDescr,'') As Store_, ISNULL(gdCompany.DisplayName,'') As Company_, ISNULL(FinYr.YearName,'') As Fiscal_Year_, " & _
            " Particulars = ISNULL(opt.OptionName,'') " & _
            " 	+ ( Case When Convert(int, cHdr.TrxType) in (11, 36, 46) Then ' ('+ISNULL(gdVendor.DisplayName,'')+')' " & _
            " 		When Convert(int, cHdr.TrxType) in (26, 31) Then ' ('+ISNULL(gdStore2.MainDescr,'')+')' " & _
            " 		Else '' End), " & _
            " " & _
            " ISNULL(itm.ItemNo,'') As Item_Code, ISNULL(itm.IntroCode, '') As Item_Ref, ISNULL(itm.ItemDescr,'') As Item_Description, " & _
            " ISNULL(cDtl.Qty,0) As Qty, ISNULL(cDtl.PhysicalQty,0) As Physical_Qty, ISNULL(cDtl.AcceptedQty,0) As Accepted_Qty, " & _
            " ISNULL(cDtl.PhysicalStockQty,0) As Physical_Stock_Taking_Qty, ISNULL(cDtl.StockQty,0) As Stock_in_hand, " & _
            " " & _
            " " & strSelect & " " & _
            " cHdr.Remarks, ISNULL(umAdd.UserName,'') As Created_by, cHdr.recAddDt As Created_on, ISNULL(um.UserName,'') As Modified_by, cHdr.recDt As Modified_on " & _
            " From ChallanHdr cHdr " & _
            " Inner Join GenMst gdStore on gdStore.pGenRowID = cHdr.StoreID " & _
            " Inner Join OptionTable opt on opt.OptionID Like '900071%' And Substring(opt.OptionID,8,2) = cHdr.TrxType " & _
            " Inner Join AssoHeader gdCompany on gdCompany.pRowID = cHdr.CompanyID " & _
            " Inner Join FinancialYear FinYr on FinYr.pRowID = cHdr.FinYearID " & _
            " Left Join Assoheader gdVendor on gdVendor.pRowID = cHdr.VendorID " & _
            " Left Join GenMst gdStore2 on gdStore2.pGenRowID = cHdr.ToStoreID " & _
            " Left Join UserMaster um On um.pUserID = cHdr.recUser " & _
            " Left Join UserMaster umAdd On umAdd.pUserID = cHdr.recAddUser " & _
            " Left Join ChallanDtl cDtl on cDtl.ChallanHdrID = cHdr.pRowID " & _
            " Left Join ItemMst itm On itm.pRowID = cDtl.ItemID " & _
            " " & strJoin & " " & _
            " Where 1=1 "
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        ' -- Stock Transaction Types -----------------------------
        If Val(arrParamString(22)) > 0 Then
            strSql &= " And Convert(int, cHdr.TrxType) = " & Val(arrParamString(22)) & " "
        End If
        If Trim(CommonFxn.User.UserPreferences.Item("StockTrxTypes")) <> "" Then
            strSql &= " And Convert(int, cHdr.TrxType) in (" & Trim(CommonFxn.User.UserPreferences.Item("StockTrxTypes")) & ") "
        End If
        ' -- End - Stock Transaction Types -----------------------

        ' -- Transaction Action ----------------------------------
        Select Case Val(arrParamString(23))
            Case 11                     ' 11 - Rejected, but yet not returned
                strSql &= " And Convert(int, cHdr.trxType) = 11 And cHdr.Status = 20 " & _
                    " And cDtl.PhysicalQty > cDtl.AcceptedQty And cDtl.pRowID not in (Select cRtnDtl.ChallanDtlID From ChallanDtl cRtnDtl " & _
                    "                                                   Where cRtnDtl.ChallanDtlID = cDtl.pRowID) "

            Case 26                     ' 26 - Issued to Store, but yet not received
                strSql &= " And Convert(int, cHdr.TrxType) = 26 And cHdr.Status = 20 And cRecvRef.pRowID is null "

            Case 12, 31, 36, 46         '   31 - Received from Store, but different than issued
                '                           36 - Returned to Vendor, but different than rejected
                '                           12 - Received from Production, but different than produced
                '                           46 - Dispatched to Customer, but different than invoiced
                strSql &= " And Convert(int, cHdr.trxType) = " & Val(arrParamString(23)) & " " & _
                    " And cHdr.Status = 20 And cDtl.PhysicalQty <> cDtl.Qty "

            Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                strValue = " Select cp1.pRowID, cp1.ContextType, cp1.ContextID " & _
                    " From Comment cp1 Where cp1.ContextType = '51' "

                strSql &= " And (Select Count(*) from (" & strValue & ") c1 " & _
                    "               Where c1.ContextID = POHdr.pRowID "
                If Val(arrParamString(23)) = 31 Then
                    strSql &= " /* Comment Not Read by User */ " & _
                        " And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                           Where cl1.CommentHdrID = c1.pRowID " & _
                        "                               And cl1.recUser = '" & CommonFxn.User.ID & "') "
                End If
                strSql &= "           ) > 0 "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Action ----------------------------------------

        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 98, 99               ' 1 - Transaction Date; 2 - Effective Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "StockDt", "TrxDt")))
                strSql &= " And cHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, cHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- Fiscal Year -----------------------------------------
        If Trim(arrParamString(25)) <> "" Then strSql &= " and cHdr.FinYearID = '" & Trim(arrParamString(25)) & "' "
        ' -- End - Fiscal Year -----------------------------------

        ' -- Transaction Status ----------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open
                strSql &= " And (Convert(int,cHdr.Status) < 20) "

            Case 20                  ' 20 - Ready
                strSql &= " And (Convert(int,cHdr.Status) = 20) "

            Case 50                  ' 50 - Cancelled
                strSql &= " And (Convert(int,cHdr.Status) = 50) "

            Case 65                  ' 70 - Approved
                strSql &= " And (Convert(int,cHdr.Status) = 70) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Transaction Status ----------------------------

        ' -- Search ----------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            strSql &= " And (cHdr.ChallanNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or cHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or cHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                " Or ISNULL(opt.OptionName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdStore.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdCompany.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(FinYr.YearName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdVendor.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdStore2.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(cHdr.ChallanRefNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or cDtl.ItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                " Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   ) "
        End If
        ' -- End - Search ----------------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Item
        If Trim(arrParamString(60)) <> "" Then strSql &= " And cDtl.ItemID = '" & Trim(arrParamString(60)) & "' "

        ' Company, Store, Party, Other Store
        strSql &= FrontObject.GetMultiSelectionHelp(" cHdr.CompanyID  ", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp(" cHdr.StoreID  ", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp(" cHdr.VendorID  ", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp(" cHdr.ToStoreID  ", Trim(arrParamString(84)))

        ' Product Category
        strSql &= FrontObject.GetMultiSelectionHelp(" gdSC.chrVal1  ", Trim(arrParamString(85)), "itm.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where gdProd.pGenRowID = Itm.ProdID ##WHERE## )")

        ' Product Sub Category
        strSql &= FrontObject.GetMultiSelectionHelp(" gdSC.chrVal1  ", Trim(arrParamString(86)), "itm.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
            " Where gdProd.pGenRowID = Itm.ProdID ##WHERE## )")

        ' Product
        strSql &= FrontObject.GetMultiSelectionHelp(" itm.ProdID", Trim(arrParamString(87)))

        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        ' == Build Main Query ==========================================================================
        strSql = " Select tbl._h_TrxType, tbl._h_ChallanHdrID, Min(tbl._h_ChallanDtlID) As _h_ChallanDtlID, " & _
            " tbl.Status_, tbl.Challan_No, tbl.Transaction_Date, tbl.Effective_Stock_Date, " & _
            " tbl.Store_, tbl.Company_, tbl.Fiscal_Year_, tbl.Particulars, " & _
            " " & _
            " tbl.Item_Code, tbl.Item_Ref, tbl.Item_Description, tbl.Product_, " & _
            " tbl.Rate, tbl.Unit_of_Qty, tbl.Color_, tbl.Expiry_Date, tbl.Size_, " & _
            " SUM(tbl.Qty) As Qty, SUM(tbl.Physical_Qty) As Physical_Qty, SUM(tbl.Accepted_Qty) As Accepted_Qty, " & _
            " SUM(tbl.Physical_Stock_Taking_Qty) As Physical_Stock_Taking_Qty, SUM(tbl.Stock_in_hand) As Stock_in_hand, " & _
            " " & _
            " tbl.Challan_Reference, tbl.Remarks, tbl.Comments_, tbl.Enclosures_, " & _
            " tbl.Created_by, tbl.Created_on, tbl.Modified_by, tbl.Modified_on " & _
            " From (" & strSql & ") tbl " & _
            " Where 1=1 "
        ' -- Search ----------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            strSql &= " And (tbl.Challan_Reference like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or tbl.Product_ like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or tbl.Color_ like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or tbl.Size_ like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   ) "
        End If
        ' -- End - Search ----------------------------------------
        strSql &= " Group by tbl._h_TrxType, tbl._h_ChallanHdrID, " & _
            " tbl.Status_, tbl.Challan_No, tbl.Transaction_Date, tbl.Effective_Stock_Date, " & _
            " tbl.Store_, tbl.Company_, tbl.Fiscal_Year_, tbl.Particulars, " & _
            " tbl.Item_Code, tbl.Item_Ref, tbl.Item_Description, tbl.Product_, " & _
            " tbl.Rate, tbl.Unit_of_Qty, tbl.Color_, tbl.Expiry_Date, tbl.Size_, " & _
            " tbl.Challan_Reference, tbl.Remarks, tbl.Comments_, tbl.Enclosures_, " & _
            " tbl.Created_by, tbl.Created_on, tbl.Modified_by, tbl.Modified_on " & _
            " Order By tbl.Transaction_Date, _h_ChallanDtlID, tbl._h_ChallanHdrID "
        ' == End - Build Main Query ====================================================================

        ds = CommonFxn.GetData(strSql)
        StockStatement076 = ds.Tables(0)
    End Function
#End Region
#Region " 077 - Generate - Stock Statement "
    Public Function StockStatement077() As DataTable
        Dim strSql, strSelect, strJoin, strValue, strValue1 As String

        strReportName = "Stock Statement - RM"

        strSql = "" : strSelect = "" : strJoin = "" : strValue = "" : strValue1 = ""
        ' == If Columns are Picked to VIEW =============================================================

        ' -- Rate ------------------------------------------------
        If dtUserColumnName.Select("FieldName='Rate'").Length > 0 Then
            strSelect &= " ISNULL(cDtl.Rate,0) As Rate, "
        Else : strSelect &= " Convert(money,0) As Rate, "
        End If
        ' -- End - Rate ------------------------------------------

        ' -- Unit ------------------------------------------------
        If dtUserColumnName.Select("FieldName='Unit_of_Qty'").Length > 0 Then
            strSelect &= " Unit_of_Qty = (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End), "
            strJoin &= "Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = mm.PurchUnitID "
        Else : strSelect &= " Convert(varchar(100),'') As Unit_of_Qty, "
        End If
        ' -- End - Unit ------------------------------------------

        ' -- Color -----------------------------------------------
        If dtUserColumnName.Select("FieldName='Color_'").Length > 0 Then
            strSelect &= " ISNULL(gdColor.MainDescr,'') As Color_, "
            strJoin &= "Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = cDtl.ColorID "
        Else : strSelect &= " Convert(varchar(100),'') As Color_, "
        End If
        ' -- End - Color -----------------------------------------

        ' -- Expiry Date -----------------------------------------
        If dtUserColumnName.Select("FieldName='Expiry_Date'").Length > 0 Then
            strSelect &= " cDtl.ExpiryDt As Expiry_Date, "
        Else : strSelect &= " Convert(datetime,null) As Expiry_Date, "
        End If
        ' -- End - Size ------------------------------------------

        ' -- Size ------------------------------------------------
        If dtUserColumnName.Select("FieldName='Size_'").Length > 0 Then
            strSelect &= " ISNULL(gdSize.SizeGroupDescr,'') As Size_, "
            strJoin &= "Left Join GenSizeGroupMst gdSize on gdSize.pRowID = cDtl.SizeID "
        Else : strSelect &= " Convert(varchar(100),'') As Size_, "
        End If
        ' -- End - Size ------------------------------------------

        ' -- Challan Ref -----------------------------------------
        If dtUserColumnName.Select("FieldName='Challan_Reference'").Length > 0 Then
            strSelect &= "  Convert(varchar(100), Case " & _
                "           When Convert(int, cHdr.TrxType) in (11) Then 'Supplier Challan No. ' + cHdr.ChallanRefNo " & _
                "                           + (Case When cHdr.ChallanRefDt is null Then '' Else ' dated '+ Convert(varchar,cHdr.ChallanRefDt,3) End) " & _
                "		    When Convert(int, cHdr.TrxType) in (26) Then 'Receipt Challan No. '+ISNULL(cRecvRef.ChallanNo,'') " & _
                "                           + (Case When cRecvRef.StockDt is null Then '' Else ' dated '+ Convert(varchar,cRecvRef.StockDt,3) End) " & _
                "		    When Convert(int, cHdr.TrxType) in (31) Then 'Issue Challan No. '+ISNULL(cIssueRef.ChallanNo,'') " & _
                "                           + (Case When cIssueRef.StockDt is null Then '' Else ' dated '+ Convert(varchar,cIssueRef.StockDt,3) End) " & _
                "           When Convert(int, cHdr.TrxType) in (13, 53) Then 'Issue Challan No. '+ISNULL(cIssuePROHdr.ChallanNo,'') " & _
                "                           + (Case When cIssuePROHdr.StockDt is null Then '' Else ' dated '+ Convert(varchar,cIssuePROHdr.StockDt,3) End) " & _
                "           When Convert(int, cHdr.TrxType) in (54) Then 'Issue Challan No. '+ISNULL(cIssueJWHdr.ChallanNo,'') " & _
                "                           + (Case When cIssueJWHdr.StockDt is null Then '' Else ' dated '+ Convert(varchar,cIssueJWHdr.StockDt,3) End) " & _
                "		    When Convert(int, cHdr.TrxType) in (36) Then 'Receipt Challan No. '+ISNULL(cRtnHdr.ChallanNo,'') " & _
                "                           + (Case When cRecvRef.StockDt is null Then '' Else ' dated '+ Convert(varchar,cRtnHdr.StockDt,3) End) " & _
                "		    When Convert(int, cHdr.TrxType) in (23, 24) Then 'Vendor PO No. '+ISNULL(ProdHdr.IIVPONo,'') " & _
                "                           + (Case When ProdHdr.VPODate is null Then '' Else ' dated '+ Convert(varchar,ProdHdr.VPODate,3) End) " & _
                "        Else '' End) As Challan_Reference, "
            strJoin &= "Left Join ChallanHdr cIssueRef on Convert(int, cIssueRef.TrxType) = 26 And Convert(int, cHdr.TrxType) = 31 And cIssueRef.pRowID = cHdr.ChallanRefID " & _
                " Left Join ChallanHdr cRecvRef on Convert(int, cRecvRef.TrxType) = 31 And Convert(int, cHdr.TrxType) = 26 And cRecvRef.ChallanRefID = cHdr.pRowID " & _
                " " & _
                " Left Join ChallanDtl cRtnDtl On cRtnDtl.pRowID = cDtl.ChallanDtlID " & _
                " Left Join ChallanHdr cRtnHdr On Convert(int, cRtnHdr.TrxType) = 11 And cRtnHdr.pRowID = cRtnDtl.ChallanHdrID " & _
                " " & _
                " Left Join ChallanDtl cRtnJWDtl On cRtnJWDtl.pRowID = cDtl.ChallanDtlID " & _
                " Left Join ChallanHdr cIssueJWHdr On Convert(int, cIssueJWHdr.TrxType) = 24 And cIssueJWHdr.pRowID = cRtnJWDtl.ChallanHdrID " & _
                " " & _
                " Left Join ChallanDtl cRtnPRODtl On cRtnPRODtl.pRowID = cDtl.ChallanDtlID " & _
                " Left Join ChallanHdr cIssuePROHdr On Convert(int, cIssuePROHdr.TrxType) = 23 And cIssuePROHdr.pRowID = cRtnPRODtl.ChallanHdrID " & _
                " " & _
                " Left Join VPOItemDtl ProdItemDtl On ProdItemDtl.pRowID = cDtl.VPOItemDtlID " & _
                " Left Join VPOHdr ProdHdr On ProdHdr.pRowID = ProdItemDtl.VPOHdrID "

        Else : strSelect &= " Convert(varchar(100),'') As Challan_Reference, "
        End If
        ' -- End - Challan Ref -----------------------------------

        ' -- Comments --------------------------------------------
        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strSelect &= "Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where c1.ContextType = '36' And c1.ContextID = cHdr.pRowID " & _
                    "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') /* Not Read */ " & _
                    "       ) ) + ' of ' + " & _
                    " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where c1.ContextType = '36' And c1.ContextID = cHdr.pRowID)) " & _
                    "       + ' Unread' as Comments_, "
        Else : strSelect &= " Convert(varchar(20),'') As Comments_, "
        End If
        ' -- End - Comments --------------------------------------

        ' -- Enclosures ------------------------------------------
        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then
            strSelect &= "Convert(varchar(20),(Select Count(*) From Enclosures e1 " & _
                "                           Where e1.ContextType = '36' And e1.ContextID = cHdr.pRowID) ) " & _
                "                   + ' Enclosure(s)' as Enclosures_, "
        Else : strSelect &= " Convert(varchar(20),'') As Enclosures_, "
        End If
        ' -- End - Enclosures ------------------------------------
        ' ==============================================================================================

        ' == Base Query ================================================================================
        strSql = " Select cHdr.TrxType As _h_TrxType, cHdr.pRowID As _h_ChallanHdrID, cDtl.pRowID As _h_ChallanDtlID, " & _
            " Status_ = (Case cHdr.Status When 20 Then 'Ready' When 50 Then 'Cancel' When 70 Then 'Approved' Else 'In-progress' End), " & _
            " cHdr.ChallanNo As Challan_No, cHdr.TrxDt As Transaction_Date, ISNULL(cDtl.StockDt,cHdr.StockDt) As Effective_Stock_Date, " & _
            " ISNULL(gdStore.MainDescr,'') As Store_, ISNULL(gdCompany.DisplayName,'') As Company_, ISNULL(FinYr.YearName,'') As Fiscal_Year_, " & _
            " Particulars =  Case cHdr.numVal1 When 0 Then Replace( ISNULL(opt.OptionName,''),'Vendor','Supplier') Else ISNULL(opt.OptionName,'')end " & _
            " 	+ ( Case When Convert(int, cHdr.TrxType) in (11, 36) Then ' ('+ISNULL(gdVendor.DisplayName,'')+')' " & _
            " 		When Convert(int, cHdr.TrxType) in (26, 31) Then ' ('+ISNULL(gdStore2.MainDescr,'')+')' " & _
            " 		Else '' End), " & _
            " " & _
            " ISNULL(mm.ItemDescr,'') As Material_, ISNULL(Catg.SubDescr,'') As Category_, ISNULL(sDt.MainDescr,'') As Material_Type_," & _
            " ISNULL(cDtl.Qty,0) As Qty, ISNULL(cDtl.PhysicalQty,0) As Physical_Qty, ISNULL(cDtl.AcceptedQty,0) As Accepted_Qty, " & _
            " ISNULL(cDtl.PhysicalStockQty,0) As Physical_Stock_Taking_Qty, ISNULL(cDtl.StockQty,0) As Stock_in_hand, " & _
            " " & _
            " " & strSelect & " " & _
            " cHdr.Remarks, ISNULL(umAdd.UserName,'') As Created_by, cHdr.recAddDt As Created_on, ISNULL(um.UserName,'') As Modified_by, cHdr.recDt As Modified_on " & _
            " From ChallanHdr cHdr " & _
            " Inner Join GenMst gdStore on gdStore.pGenRowID = cHdr.StoreID " & _
            " Inner Join OptionTable opt on opt.OptionID Like '900071%' And Substring(opt.OptionID,8,2) = cHdr.TrxType " & _
            " Inner Join AssoHeader gdCompany on gdCompany.pRowID = cHdr.CompanyID " & _
            " Inner Join FinancialYear FinYr on FinYr.pRowID = cHdr.FinYearID " & _
            " Left Join Assoheader gdVendor on gdVendor.pRowID = cHdr.VendorID " & _
            " Left Join GenMst gdStore2 on gdStore2.pGenRowID = cHdr.ToStoreID " & _
            " Left Join UserMaster um On um.pUserID = cHdr.recUser " & _
            " Left Join UserMaster umAdd On umAdd.pUserID = cHdr.recAddUser " & _
            " Left Join ChallanDtl cDtl on cDtl.ChallanHdrID = cHdr.pRowID " & _
            " Left Join vwMaterialMst mm On mm.pRowID = cDtl.ItemID " & _
            " Left Join gdMaterialCategory Catg On mm.CategoryID = Catg.pGenRowID" & _
            " Left Join SysData22 sDt On mm.ItemTypeID = sDt.MainID And sDt.GenID='03'" & _
            " " & strJoin & " " & _
            " Where 1=1 And cHdr.numVal1 = 0"
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        ' -- Stock Transaction Types -----------------------------
        If Val(arrParamString(22)) > 0 Then
            strSql &= " And Convert(int, cHdr.TrxType) = " & Val(arrParamString(22)) & " "
        End If
        If Trim(CommonFxn.User.UserPreferences.Item("StockTrxTypes")) <> "" Then
            strSql &= " And Convert(int, cHdr.TrxType) in (" & Trim(CommonFxn.User.UserPreferences.Item("StockTrxTypes")) & ") "
        End If
        ' -- End - Stock Transaction Types -----------------------

        ' -- Transaction Action ----------------------------------
        Select Case Val(arrParamString(23))
            Case 11                     ' 11 - Rejected, but yet not returned
                strSql &= " And Convert(int, cHdr.trxType) = 11 And cHdr.Status = 20 " & _
                    " And cDtl.PhysicalQty > cDtl.AcceptedQty And cDtl.pRowID not in (Select cRtnDtl.ChallanDtlID From ChallanDtl cRtnDtl " & _
                    "                                                   Where cRtnDtl.ChallanDtlID = cDtl.pRowID) "

            Case 26                     ' 26 - Issued to Store, but yet not received
                strSql &= " And Convert(int, cHdr.TrxType) = 26 And cHdr.Status = 20 And cRecvRef.pRowID is null "

            Case 13, 31, 36        '   31 - Received from Store, but different than issued
                '                           36 - Returned to Supplier, but different than rejected
                '                           13 - Received from Production, but different than produced                '                          
                strSql &= " And Convert(int, cHdr.trxType) = " & Val(arrParamString(23)) & " " & _
                    " And cHdr.Status = 20 And cDtl.PhysicalQty <> cDtl.Qty "

            Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                strValue = " Select cp1.pRowID, cp1.ContextType, cp1.ContextID " & _
                    " From Comment cp1 Where cp1.ContextType = '51' "

                strSql &= " And (Select Count(*) from (" & strValue & ") c1 " & _
                    "               Where c1.ContextID = POHdr.pRowID "
                If Val(arrParamString(23)) = 31 Then
                    strSql &= " /* Comment Not Read by User */ " & _
                        " And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                           Where cl1.CommentHdrID = c1.pRowID " & _
                        "                               And cl1.recUser = '" & CommonFxn.User.ID & "') "
                End If
                strSql &= "           ) > 0 "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Action ----------------------------------------

        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 98, 99               ' 1 - Transaction Date; 2 - Effective Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "StockDt", "TrxDt")))
                strSql &= " And cHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, cHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- Fiscal Year -----------------------------------------
        If Trim(arrParamString(25)) <> "" Then strSql &= " and cHdr.FinYearID = '" & Trim(arrParamString(25)) & "' "
        ' -- End - Fiscal Year -----------------------------------

        ' -- Transaction Status ----------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open
                strSql &= " And (Convert(int,cHdr.Status) < 20) "

            Case 20                  ' 20 - Ready
                strSql &= " And (Convert(int,cHdr.Status) = 20) "

            Case 50                  ' 50 - Cancelled
                strSql &= " And (Convert(int,cHdr.Status) = 50) "

            Case 65                  ' 70 - Approved
                strSql &= " And (Convert(int,cHdr.Status) = 70) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Transaction Status ----------------------------

        ' -- Search ----------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            strSql &= " And (cHdr.ChallanNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or cHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or cHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                " Or ISNULL(opt.OptionName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdStore.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdCompany.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(FinYr.YearName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdVendor.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdStore2.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(cHdr.ChallanRefNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or mm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   ) "
        End If
        ' -- End - Search ----------------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Material
        If Trim(arrParamString(60)) <> "" Then strSql &= " And cDtl.ItemID = '" & Trim(arrParamString(60)) & "' "

        ' Company, Store, Party, Other Store, Material Type, Material Category
        strSql &= FrontObject.GetMultiSelectionHelp(" cHdr.CompanyID  ", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp(" cHdr.StoreID  ", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp(" cHdr.VendorID  ", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp(" cHdr.ToStoreID  ", Trim(arrParamString(84)))
        strSql &= FrontObject.GetMultiSelectionHelp(" mm.ItemTypeID  ", Trim(arrParamString(85)))
        strSql &= FrontObject.GetMultiSelectionHelp(" mm.CategoryID  ", Trim(arrParamString(86)))

        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        ' == Build Main Query ==========================================================================
        strSql = " Select tbl._h_TrxType, tbl._h_ChallanHdrID, Min(tbl._h_ChallanDtlID) As _h_ChallanDtlID, " & _
            " tbl.Status_, tbl.Challan_No, tbl.Transaction_Date, tbl.Effective_Stock_Date, " & _
            " tbl.Store_, tbl.Company_, tbl.Fiscal_Year_, tbl.Particulars, " & _
            " " & _
            " tbl.Material_, tbl.Category_, tbl.Material_Type_," & _
            " tbl.Rate, tbl.Unit_of_Qty, tbl.Color_, tbl.Expiry_Date, tbl.Size_, " & _
            " SUM(tbl.Qty) As Qty, SUM(tbl.Physical_Qty) As Physical_Qty, SUM(tbl.Accepted_Qty) As Accepted_Qty, " & _
            " SUM(tbl.Physical_Stock_Taking_Qty) As Physical_Stock_Taking_Qty, SUM(tbl.Stock_in_hand) As Stock_in_hand, " & _
            " " & _
            " tbl.Challan_Reference, tbl.Remarks, tbl.Comments_, tbl.Enclosures_, " & _
            " tbl.Created_by, tbl.Created_on, tbl.Modified_by, tbl.Modified_on " & _
            " From (" & strSql & ") tbl " & _
            " Where 1=1 "
        ' -- Search ----------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            strSql &= " And (tbl.Challan_Reference like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or tbl.Color_ like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or tbl.Size_ like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   ) "
        End If
        ' -- End - Search ----------------------------------------
        strSql &= " Group by tbl._h_TrxType, tbl._h_ChallanHdrID, " & _
            " tbl.Status_, tbl.Challan_No, tbl.Transaction_Date, tbl.Effective_Stock_Date, " & _
            " tbl.Store_, tbl.Company_, tbl.Fiscal_Year_, tbl.Particulars, " & _
            " tbl.Material_, tbl.Category_, tbl.Material_Type_, " & _
            " tbl.Rate, tbl.Unit_of_Qty, tbl.Color_, tbl.Expiry_Date, tbl.Size_, " & _
            " tbl.Challan_Reference, tbl.Remarks, tbl.Comments_, tbl.Enclosures_, " & _
            " tbl.Created_by, tbl.Created_on, tbl.Modified_by, tbl.Modified_on " & _
            " Order By tbl.Transaction_Date, _h_ChallanDtlID, tbl._h_ChallanHdrID "
        ' == End - Build Main Query ====================================================================

        ds = CommonFxn.GetData(strSql)
        StockStatement077 = ds.Tables(0)
    End Function
#End Region
#Region " MatAllocL - PO Material Allocation "
    Public Function MaterialAllocation() As DataTable
        Dim strSql, strSelect, strJoin, strValue, strValue1, strPOTypes As String
        strPOTypes = "900011"
        strReportName = "PO Material Allocation Listing"

        strSql = "" : strSelect = "" : strJoin = "" : strValue = "" : strValue1 = ""
        ' == If Columns are Picked to VIEW =============================================================

        ' == Base Query ================================================================================
        strSql = " Select hdr.pRowID As _h_AllocHdrID, hdr.IIAllocationNo As AllocNo, ADtl.pRowID As RowID, ADtl.MaterialID, ISNULL(ADtl.MatReqQty,0) As MatReqQty, " & _
            " ADtl.POMRPID, ISNULL(ADtl.POMRPCSID,'') As POMRPCSID, ISNULL(ADtl.MatAllocateQty,0) As MatAllocateQty, ADtl.POMatAllocationHdrID, " & _
            " Dtl.pRowID As D_RowID, Dtl.ItemID As ItemID, Dtl.OrderQty As OrderQty, " & _
            " MatStatus = Case Adtl.MatStatus When 1 Then 'Allocated' When 2 Then 'Released' When 3 Then 'Deallocated' Else (Case When hdr.[Status] in (70,80,85) Then 'Not Allocate' Else 'Pending' End) End, " & _
            " Mst.ItemTypeID As Mat_TypeID, " & _
            " ISNULL(Mst.ItemNo,'') As Mat_No, ISNULL(Mst.ItemDescr,'') As Mat_Descr, POHdr.Status As POStatus,  " & _
            " ISNULL(Left(Itm.ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))),'') As ItemNo, ISNULL(LTRIM(RTRIM(Itm.ItemDescr)),'') As ItemDescr," & _
            " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS PONo, " & _
            " ISNULL(c.DisplayName,'') As Customer, ISNULL(POHdr.IIPONo,'') as IIPONo, hdr.[Status] As AllocStatus, Adtl.recDt As DOM, Adtl.MatAllocateDt As AllocDt, " & _
            " POHdr.ReciptDate As PODt, Adtl.recAddDt As DOC" & _
            " From POMaterialAllocationDtl ADtl  " & _
            " Inner Join POMaterialAllocationHdr hdr On Adtl.POMatAllocationHdrID = hdr.pRowID " & _
            " Inner Join PoHdr On PoHdr.pRowID = Hdr.pRowID" & _
            " INNER JOIN AssoHeader c on c.pRowID = POHdr.CustomerID " & _
            " Inner Join ItemMst Itm On Itm.pRowID = ADtl.ItemID " & _
            " Inner Join POItemDtl Dtl on Dtl.pRowID=ADtl.POItemDtlID " & _
            " Inner Join POItemHdr POIH On POIH.pRowID = Dtl.POItemHdrID " & _
            " Left Join vWMaterialMst Mst On Mst.pRowID=ADtl.MaterialID " & _
            " Where ADtl.POMatAllocationHdrID <> '' And ADtl.RecEnable=1 And hdr.RecEnable = 1 "

        ' == Advance Search ============================================================================

        ' ----- Quick Search ---------------------------------------------------
        If (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
            strValue = Trim(arrParamString(46))
            strSql &= " And (hdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
              " Or hdr.IIAllocationNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
              " Or PoHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
              " Or PoHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
              " Or ISNULL(c.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
              " Or PoHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
              " ) "
        End If

        ' -----Company Search --------------------------------------------------
        If Trim(arrParamString(23)) <> "" Then strSql &= " And POHdr.CompanyID = '" & Trim(arrParamString(23)) & "' "

        ' ----- Period ---------------------------------------------------------
        If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
            Select Case Val(arrParamString(24))
                Case 1, 2, 99, 98
                    strValue = IIf(Val(arrParamString(24)) = 1, "hdr.AllocationDate", IIf(Val(arrParamString(24)) = 2, "POHdr.ReciptDate", IIf(Val(arrParamString(24)) = 98, "hdr.recDt", "hdr.recAddDt")))
                    strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                       " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            End Select
        End If

        ' ----- Status ---------------------------------------------------------
        If Not arrParamString(25) Is Nothing Then
            Select Case Val(arrParamString(25))
                Case 0, 20, 18, 50, 65, 70, 80, 85
                    strValue = arrParamString(25)
                    strSql &= " And hdr.Status='" & strValue & "' "
            End Select
        End If

        ' ----- Allocation No Search -------------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strValue = Trim(arrParamString(47))
            strSql &= " And (hdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or hdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                " Or hdr.IIAllocationNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " ) "
        End If

        ' ===== Right Side Selection Criteria ==================================

        ' Customer; Buyer; Department; Customer Country
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Product Category
        strSql &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(89)), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POIH.pRowID ##WHERE## )")

        ' Product Sub-Category
        strSql &= FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", Trim(arrParamString(90)), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Where POItemDtl.POItemHdrID = POIH.pRowID ##WHERE## )")

        ' Product
        strSql &= FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(91)), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POIH.pRowID ##WHERE## )")

        ' Team; MR; QR; LR; QPA
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(92)))
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(93)))
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(94)))
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(95)))
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(96)))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(97)))
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(98)))
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(99)))
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(100)))
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(101)))

        ' Base Material Category
        strSql &= FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(102)), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials im on im.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = im.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POIH.pRowID ##WHERE## )")

        ' Base Material
        strSql &= FrontObject.GetMultiSelectionHelp("im.MaterialID", Trim(arrParamString(103)), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials im on im.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POIH.pRowID ##WHERE## )")

        ' Ship Via
        strSql &= FrontObject.GetMultiSelectionHelp("POIH.ShipModeID", Trim(arrParamString(107)))
        strSql &= FrontObject.GetMultiSelectionHelp("POIH.PortOfLoadingID", Trim(arrParamString(108)))
        strSql &= FrontObject.GetMultiSelectionHelp("POIH.PortOfDischargeID", Trim(arrParamString(109)))

        ' Project Name
        strSql &= FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(110)))

        '' POItemDtl -> Item Master
        '' Production Route, Composition, Quota Category, Size Group, Theme
        strValue = "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POIH.pRowID  ##WHERE## )"
        strSql &= FrontObject.GetMultiSelectionHelp("itm.TnAID", Trim(arrParamString(104)), strValue)
        strSql &= FrontObject.GetMultiSelectionHelp("itm.ComposID", Trim(arrParamString(105)), strValue)
        strSql &= FrontObject.GetMultiSelectionHelp("itm.QCatgID", Trim(arrParamString(106)), strValue)
        strSql &= FrontObject.GetMultiSelectionHelp("itm.ThemeID", Trim(arrParamString(113)), strValue)
        strSql &= FrontObject.GetMultiSelectionHelp("ISNULL(POIH.SizeGroupID, itm.SizeGroupID)", Trim(arrParamString(114)), strValue)

        ' Activity
        strValue = "POIH.pRowID IN (SELECT POItemDtl.POItemHdrID " & _
                " FROM POItemDtl " & _
                " INNER JOIN POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                " WHERE POItemDtl.POItemHdrID = POIH.pRowID ##WHERE## ) "
        strSql &= FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111), strValue)

        ' Team Coordinator
        strSql &= FrontObject.GetMultiSelectionHelp("Team.CoUserID", arrParamString(112))

        ' Responsibility
        strValue = "POIH.pRowID IN (SELECT POItemDtl.POItemHdrID " & _
            " FROM POItemDtl " & _
            " INNER JOIN POTnA ON POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            " INNER JOIN SubTeamHeader res ON res.pRowID = POTnA.SubTeamID " & _
            " WHERE POItemDtl.POItemHdrID = POIH.pRowID ##WHERE##) "
        strSql &= FrontObject.GetMultiSelectionHelp("res.HeadUserID", Trim(arrParamString(115)), strValue)

        ' Season + Part
        strValue = "POHdr.pRowID in (SELECT PO1.pRowID FROM POHdr PO1 " & _
           " INNER JOIN POItemHdr Hdr1 ON Hdr1.POID = PO1.pRowID " & _
           " INNER JOIN POItemDtl Dtl1 ON Dtl1.POItemHdrID = Hdr1.pRowID " & _
           " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
           " Where PO1.pRowID = POHdr.pRowID  ##WHERE## )"
        strSql &= FrontObject.GetMultiSelectionHelp("ISNULL(PO1.SeasonID, itm.SeasonID) + ')SI(' + ISNULL(itm.IntroCode2,'')", Trim(arrParamString(116)), strValue)

        ' == End - Build Main Query ====================================================================

        ds = CommonFxn.GetData(strSql)
        MaterialAllocation = ds.Tables(0)
    End Function
#End Region
End Class
