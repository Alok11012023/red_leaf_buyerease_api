Partial Public Class ReportFxn

#Region " 018POL - Generate - Product Offer Listing "
    Public Function ProductOfferListing018() As DataTable
        Dim strSql, strValue As String

        ' ---------------------------------------------------------------------------
        strSql = "Select PoOfHdr.pRowID, PoOfHdr.OfferNo As OfferNo,PoOfHdr.OfferName, " & _
            " PoOfHdr.OfferDt, PoOfHdr.OfferValidDt, " & _
            " PoOfHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
            " ISNULL(PoOfHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
            " ISNULL(GenDept.MainDescr,'') as CustomerDepartment, " & _
            " " & _
            " ISNULL(Co.DisplayName,'') as CompanyName, " & _
            " ISNULL(Mer.DisplayName,'') as Merchendiser, " & _
            " ISNULL(Team.TeamDescr,'') as TeamDescr, ISNULL(teamCo.UserName,'') as Coordinator, " & _
            " ISNULL(umMR.UserName,'') as MR,  " & _
            " ISNULL(GenC.MainDescr,'') as CurrencyDescr, ISNULL(GenP.MainDescr,'') as PriceTermDescr, " & _
            " ISNULL(GenPay.MainDescr, '') as PaymentDescr, ISNULL(GenSea.MainDescr, '') as SeasonDescr, " & _
            " (Case When ISNULL(PoOfHdr.Status,0) = 0 Then 'Work' Else (Case When PoOfHdr.Status = 20 Then 'Approve' Else 'Close' End ) End )as Status, "

        strSql &= " (Select Count(*) from Enclosures e1 Where e1.ContextType = '86' And e1.ContextID = PoOfHdr.pRowID) As EnclCount, " & _
            " ISNULL(um.UserName,'') As recUserName, 0 as recDirty, "

        strSql &= "pdtl.pRowID as ItemID, pdtl.StyleID, pdtl.OfferHdrID, ISNULL(im.ItemNo,'') as ItemCode, ISNULL(im.IntroCode,'') as IntroCode, pdtl.StyleRefNo, " & _
            " ISNULL(pdtl.Particulars,'') As Particulars,pdtl.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(im.ImageName,'') as ImageName,  " & _
            " Item_Image = Case ISNULL(im.ImageName,'') When '' Then null Else Rtrim(Ltrim('Community\Images\' + ISNULL(im.ImageName,'') )) End, " & _
            " ISNULL(im.ImageName,'') as _h_Item_Image_Name, " & _
            " Convert(int,120) as _h_Item_Image_Width, Convert(int,120) as _h_Item_Image_Height, im.ImageExtn as _h_Item_Image_ReportExtn, " & _
            " " & _
            " ISNULL(pdtl.SampleRequestID,'') as SRID, ISNULL(pdtl.Rate,0) As Rate, ISNULL(pdtl.Qty,0) as Qty, " & _
            " clr.MainDescr as ColorDescr, " & _
            " Isnull((Select  Data from dbo.split(SReq.IDimn,'x') where ID=2), 0) as Item_Length," & _
            " Isnull((Select  Data from dbo.split(SReq.IDimn,'x') where ID=3), 0) as Item_Height," & _
            " Isnull((Select  Data from dbo.split(SReq.IDimn,'x') where ID=4), 0) as Item_Width," & _
            " Isnull((Select  Data from dbo.split(SReq.IPDimn,'x') where ID=2), 0) as Inner_Length," & _
            " Isnull((Select  Data from dbo.split(SReq.IPDimn,'x') where ID=3), 0) as Inner_Height," & _
            " Isnull((Select  Data from dbo.split(SReq.IPDimn,'x') where ID=4), 0) as Inner_Width," & _
            " Isnull((Select  Data from dbo.split(SReq.OPDescr,'x') where ID=2), 0) as Master_Length," & _
            " Isnull((Select  Data from dbo.split(SReq.OPDescr,'x') where ID=3), 0) as Master_Height," & _
            " Isnull((Select  Data from dbo.split(SReq.OPDescr,'x') where ID=4), 0) as Master_Width," & _
            " Isnull((Select  Data from dbo.split(SReq.PalletDimn,'x') where ID=2), 0) as Pallet_Length," & _
            " Isnull((Select  Data from dbo.split(SReq.PalletDimn,'x') where ID=3), 0) as Pallet_Height," & _
            " Isnull((Select  Data from dbo.split(SReq.PalletDimn,'x') where ID=4), 0) as Pallet_Width," & _
            " ISnull(pdtl.Qty,0) as IQty,Isnull(pdtl.InnerQty,0) as IPQty,Isnull(pdtl.MasterQty,0) as OPQty,Isnull(SReq.PalletQty,0) as PalletQty," & _
            " ISnull(pdtl.Weight,0) as IWt,Isnull(SReq.IPWt,0) as IPWt,Isnull(SReq.OPWt,0) as OPWt,Isnull(SReq.PalletWt,0) as PalletWt," & _
            " Isnull(im.UPCNo,'') as ItemBarCodeValue,Isnull(SReq.InnerBarCodeValue,'') as InnerBarCodeValue, " & _
            " Isnull(SReq.MstPackBarCodeValue,'') as MstPackBarCodeValue,Isnull(SReq.PalletBarCodeValue,'') as PalletBarCodeValue, " & _
            " Isnull(HSCODE,'') as HSCODE,Isnull(IntroCode,'') as Customer_Code, IsNull(SReq.Max_20Ft,0) as Qty_Per_Container_20, " & _
            " Isnull(SReq.Max_40Ft,0) as Qty_Per_Container_40,isnull(SReq.Max_40Ft_HC,0) as Qty_Per_Container_40HC "
        strSql &= " From Product_OfferHdr PoOfHdr " & _
            " Left Join AssoHeader Cust On Cust.pRowID = PoOfHdr.CustomerID " & _
            " " & _
            " Left Join AssoHeader Co On Co.pRowID = PoOfHdr.CompanyID " & _
            " Left Join TeamHdr Team On Team.pRowID = PoOfHdr.TeamID " & _
            " Left Join UserMaster teamCO On teamCO.pUserID = team.CoUserID " & _
            " Left Join SubTeamHeader umMR on umMR.pRowID = PoOfHdr.MRTeam " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = PoOfHdr.BuyerID   And AssoBuy.ContType <= '30' " & _
            " Left Join AssoDepartment aDept On aDept.pRowID = PoOfHdr.DeptID " & _
            " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
            " Left Join AssoContact Mer On Mer.pRowID = PoOfHdr.MerchID " & _
            " Left Join GenMst GenC On GenC.pGenRowID = PoOfHdr.CurrencyID " & _
            " Left Join GenMst GenP On GenP.pGenRowID = PoOfHdr.PriceTermID " & _
            " Left Join GenMst GenPay On GenPay.pGenRowID = PoOfHdr.PaymentID " & _
            " Left Join GenMst GenSea On GenSea.pGenRowID = PoOfHdr.SeasonID " & _
            " Left Join UserMaster um On um.pUserID = PoOfHdr.recUser "

        strSql &= " Left Join Product_OfferDtl pdtl on pdtl.OfferHdrID = PoOfHdr.pRowID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = pdtl.VendorID " & _
            " Inner join ItemMst im on im.pRowID=pdtl.StyleID " & _
            " Left join genMst clr on clr.pGenrowID=pdtl.ColorID " & _
            " left join SampleRqstHdr SReq on SReq.pRowID=pdtl.SampleRequestID " & _
            " Where 1=1 "


        ' -- Advance Search ----------------------------------------

        ' -- Company ----------------------------------------
        If Trim(arrParamString(23)) <> "" Then strSql &= " And  PoOfHdr.CompanyID ='" + arrParamString(23) + "'"
        ' -- Period ----------------------------------------------
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 98, 99           ' 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", "recDt")
                strSql &= " And PoOfHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, PoOfHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 96, 97           ' 96 - Offer Date; 97 - Offer Valid Date
                strValue = IIf(Val(arrParamString(24)) = 96, "OfferDt", "OfferValidDt")
                strSql &= " And PoOfHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, PoOfHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 19           ' 19 - Shipment Date
                strValue = "ShipmentDate"
                strSql &= " And PoOfHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, PoOfHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------
        strValue = Trim(arrParamString(47))
        If strValue <> "" Then
            strSql &= "AND ( PoOfHdr.OfferNo like '%" & Replace(Trim(strValue), "'", "") & "%' ) "
        End If


        If Trim(arrParamString(26)) <> "" And Val(Trim(arrParamString(26))) <> 99 Then strSql &= " And  PoOfHdr.Status =" + arrParamString(26) + ""

        ' Customer; Buyer; Department; Customer Country
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.CustomerID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.BuyerID", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.DeptID", Trim(arrParamString(84)))
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "PoOfHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = PoOfHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        'strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.VendorID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("pdtl.VendorID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.MerchID", Trim(arrParamString(86)))
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "PoOfHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = PoOfHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "PoOfHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = PoOfHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Product Category
        strSql &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(89)), "im.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where gdProd.pGenRowID = im.ProdID ##WHERE## )")

        ' Product Sub-Category
        strSql &= FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", Trim(arrParamString(90)), "im.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
            " Where gdProd.pGenRowID = im.ProdID ##WHERE## )")

        ' Product
        strSql &= FrontObject.GetMultiSelectionHelp("im.ProdID", Trim(arrParamString(91)))

        ' Team; MR; QR; LR; QPA
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.TeamID", Trim(arrParamString(92)))
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.MRTeam", Trim(arrParamString(93)))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.SeasonID", Trim(arrParamString(94)))
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.CurrencyID", Trim(arrParamString(95)))
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.PriceTermID", Trim(arrParamString(96)))
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.PaymentID", Trim(arrParamString(97)))
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.ShipmentDateTerm", Trim(arrParamString(98)))

        ' Base Material Category      
        strSql &= FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(99)), "im.pRowID in (Select mat.ItemID From vwItemMstMaterials mat " & _
            " Inner Join MaterialMst mm On mm.pRowID = mat.MaterialID " & _
            " Where mat.ItemID = im.pRowID ##WHERE## )")

        ' Base Material    
        strSql &= FrontObject.GetMultiSelectionHelp("mat.MaterialID", Trim(arrParamString(100)), "im.pRowID in (Select mat.ItemID From vwItemMstMaterials mat " & _
            " Where mat.ItemID = im.pRowID ##WHERE## )")

        ' Production Route
        strSql &= FrontObject.GetMultiSelectionHelp("im.TnAID", Trim(arrParamString(101)))

        ' Composition
        strSql &= FrontObject.GetMultiSelectionHelp("im.ComposID", Trim(arrParamString(102)))

        ' Quota Category
        strSql &= FrontObject.GetMultiSelectionHelp("im.QCatgID", Trim(arrParamString(103)))

        ' Ship Via
        'strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.ShipModeID", Trim(arrParamString(107)))
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.ShipmentPort", Trim(arrParamString(104)))
        strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.DischargePort", Trim(arrParamString(105)))

        '' Size Group
        strSql &= FrontObject.GetMultiSelectionHelp("im.SizeGroupID", Trim(arrParamString(106)))

        '' Theme
        strSql &= FrontObject.GetMultiSelectionHelp("im.ThemeID", Trim(arrParamString(107)))
        '' -- End - Selection Criteria ----------------------------

        ' --------------------------------------------------------

        strSql &= " Order By POOfHdr.pRowID Desc"

        ds = CommonFxn.GetData(strSql)
        ProductOfferListing018 = ds.Tables(0)
    End Function
#End Region

#Region " 016SIL - Generate - Sample Invoice Listing "
    Public Function SampleInvoiceListing016() As DataTable
        Dim strSql, strValue As String
        ' ---------------------------------------------------------------------------
        strSql = "Select SiHdr.pRowID,ISNULL(SiHdr.SampleInvoiceNo,'') As SampleNo, " & _
            " ISNULL(SiHdr.SampleDate,'') as SampleDate," & _
            " SiHdr.CustomerID,ISNULL(Cust.DisplayName,'') as Customer, " & _
            " ISNULL(SIHdr.CompanyID,'') as CompanyID,    ISNULL(Co.DisplayName,'') As Company, " & _
            " ISNULL(SiHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
            " ISNULL(GenDept.MainDescr,'') as CustomerDepartment, " & _
            " ISNULL(GenC.MainDescr,'') as CurrencyDescr, ISNULL(GenP.MainDescr,'') as PriceTermDescr, " & _
            " ISNULL(GenPay.MainDescr, '') as PaymentDescr, ISNULL(GenSea.MainDescr, '') as SeasonDescr, " & _
            " (Case When ISNULL(SiHdr.Status,0) = 0 Then 'Work' Else (Case When SiHdr.Status = 20 Then 'Ready' " & _
            "  Else (Case When SiHdr.Status = 65 Then 'Delivered' Else (Case When SiHdr.Status = 60 Then 'Dispatched' " & _
            " Else 'Cancelled' End )End )  End ) End ) as Status, "

        strSql &= "(Select Count(*) from Enclosures e1 Where e1.ContextType = '85' And e1.ContextID = SiHdr.pRowID) As EnclCount,  " & _
            " ISNULL(um.UserName,'') As recUserName, 0 as recDirty, "

        strSql &= "ISNULL(sDtl.ItemID,'') as ItemID,ISNULL(sDtl.ItemCode,'') as ItemCode, ISNULL(sDtl.Particulars,'') as Particulars,  ISNULL(sDtl.Price,'') as Price," & _
            " ISNULL(sDtl.Sample_Qty,'') as Qty,  ISNULL(sDtl.ShipVia,'') as ShipViaID,ISNULL(GenS.MainDescr,'') as ShipVia,  " & _
            "  ISNULL(sDtl.ColorID,'') as 'ColorID',  ISNULL(GenClr.MainDescr,'') as 'Color', ISNULL(sDtl.CBM,'') as CBM, " & _
            " ISNULL(sDtl.GrossWeight,'') as GrossWeight, " & _
            " ISNULL(sDtl.NetWeight,'') as NetWeight,ISNULL(sDtl.sType,0) As sType, ISNUll(sDtl.RefID,'') as RefID, 0 As recType, '' As UPCNo, " & _
            " ISNULL(sDtl.Amount,'') as Amount, ISNULL(sDtl.Status,'0') as itmStatus, 0 as 'ToRemove', sDtl.InnerQty, sDtl.MasterQty, (sDtl.Sample_Qty/ (CASE ISNULL(sDtl.MasterQty,0) WHEN 0 THEN 1 ELSE ISNULL(sDtl.MasterQty,0) END)) As Cartons, " & _
            " Convert(image,null) As ProductImage, ISNULL(im.ImageName,'') as ImageName ," & _
            " Item_Image = Case ISNULL(im.ImageName,'') When '' Then null Else Rtrim(Ltrim('Community\Images\' + ISNULL(im.ImageName,'') )) End, " & _
            " ISNULL(im.ImageName,'') as _h_Item_Image_Name, " & _
            " Convert(int,120) as _h_Item_Image_Width, Convert(int,120) as _h_Item_Image_Height, im.ImageExtn as _h_Item_Image_ReportExtn"

        strSql &= " From Sample_InvoiceHdr SiHdr " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = SiHdr.CustomerID " & _
            " Left Join AssoHeader Co On Co.pRowID = SiHdr.CompanyID " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = SiHdr.BuyerID   And AssoBuy.ContType <= '30' " & _
            " Left Join AssoDepartment aDept On aDept.pRowID = SiHdr.DeptID " & _
            " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
            " Left Join GenMst GenC On GenC.pGenRowID = SiHdr.CurrencyID " & _
            " Left Join GenMst GenP On GenP.pGenRowID = SiHdr.PriceTermID " & _
            " Left Join GenMst GenPay On GenPay.pGenRowID = SiHdr.PaymentID " & _
            " Left Join GenMst GenSea On GenSea.pGenRowID = SiHdr.SeasonID  " & _
            " Left Join GenMst GenS on GenS.pGenRowID =SiHdr.ShipVia " & _
            " Left Join UserMaster um On um.pUserID = SiHdr.recUser  "
        strSql &= " Inner Join Sample_InvoiceDtl sDtl on SiHdr.pRowID=sDtl.SampleIncHdrID " & _
            " Inner join ItemMst im on im.pRowID =  sDtl.ItemID " & _
            "  Left Join GenMst GenClr on GenClr.GenID ='010' and GenClr.pGenRowID = sDtl.ColorID  " & _
            " Where 1=1 "

        'If strList <> "" Then strSql &= " And " & strList

        ' -- Advance Search ----------------------------------------
        'If Trim(arrParamString(2)) <> "" Then strSql &= " And  PoOfHdr.OfferValidDt >=" + CommonFxn.DateCheck.GetStr2DateToSave(Replace(arrParamString(2), "'", ""), intDtFormat) + ""
        'If Trim(arrParamString(3)) <> "" Then strSql &= " And  PoOfHdr.OfferValidDt <=" + CommonFxn.DateCheck.GetStr2DateToSave(Replace(arrParamString(3), "'", ""), intDtFormat) + ""

        ' -- Company ----------------------------------------
        If Trim(arrParamString(23)) <> "" Then strSql &= " And  SiHdr.CompanyID ='" + arrParamString(23) + "'"
        ' -- Period ----------------------------------------------
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 98, 99           ' 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", "recDt")
                strSql &= " And SiHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, SiHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 96, 97           ' 96 - Offer Date; 97 - Offer Valid Date
                strValue = IIf(Val(arrParamString(24)) = 96, "OfferDt", "OfferValidDt")
                strSql &= " And PoOfHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, PoOfHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 19           ' 19 - Shipment Date
                strValue = "ShipmentDate"
                strSql &= " And SiHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, SiHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------


        If Trim(arrParamString(26)) <> "" And Val(Trim(arrParamString(26))) <> 99 Then strSql &= " And  SiHdr.Status =" + arrParamString(26) + ""

        ' Customer; Buyer; Department; Customer Country
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.CustomerID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.BuyerID", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.DeptID", Trim(arrParamString(84)))
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "SiHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = SiHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.VendorID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.MerchID", Trim(arrParamString(86)))
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "PoOfHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = PoOfHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "PoOfHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = PoOfHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Product Category
        strSql &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(89)), "im.ProdID in (Select gdProd.pGenRowID GenMst gdProd " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where gdProd.pGenRowID = im.ProdID ##WHERE## )")

        ' Product Sub-Category
        strSql &= FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", Trim(arrParamString(90)), "im.ProdID in (Select gdProd.pGenRowID GenMst gdProd " & _
            " Where gdProd.pGenRowID = im.ProdID ##WHERE## )")

        ' Product
        strSql &= FrontObject.GetMultiSelectionHelp("im.ProdID", Trim(arrParamString(91)))

        ' Team; MR; QR; LR; QPA
        'strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.TeamID", Trim(arrParamString(92)))
        'strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.MRTeam", Trim(arrParamString(93)))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.SeasonID", Trim(arrParamString(94)))
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.CurrencyID", Trim(arrParamString(95)))
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.PriceTermID", Trim(arrParamString(96)))
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.PaymentID", Trim(arrParamString(97)))
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.ShipmentDateTerm", Trim(arrParamString(98)))

        ' Base Material Category      
        strSql &= FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(99)), "im.pRowID in (Select mat.ItemID From vwItemMstMaterials mat " & _
            " Inner Join MaterialMst mm On mm.pRowID = mat.MaterialID " & _
            " Where mat.ItemID = im.pRowID ##WHERE## )")

        ' Base Material    
        strSql &= FrontObject.GetMultiSelectionHelp("mat.MaterialID", Trim(arrParamString(100)), "im.pRowID in (Select mat.ItemID From vwItemMstMaterials mat " & _
            " Where mat.ItemID = im.pRowID ##WHERE## )")

        ' Production Route
        strSql &= FrontObject.GetMultiSelectionHelp("im.TnAID", Trim(arrParamString(101)))

        ' Composition
        strSql &= FrontObject.GetMultiSelectionHelp("im.ComposID", Trim(arrParamString(102)))

        ' Quota Category
        strSql &= FrontObject.GetMultiSelectionHelp("im.QCatgID", Trim(arrParamString(103)))

        ' Ship Via
        'strSql &= FrontObject.GetMultiSelectionHelp("PoOfHdr.ShipModeID", Trim(arrParamString(107)))
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.ShipmentPort", Trim(arrParamString(104)))
        strSql &= FrontObject.GetMultiSelectionHelp("SiHdr.DischargePort", Trim(arrParamString(105)))

        '' Size Group
        strSql &= FrontObject.GetMultiSelectionHelp("im.SizeGroupID", Trim(arrParamString(106)))

        '' Theme
        strSql &= FrontObject.GetMultiSelectionHelp("im.ThemeID", Trim(arrParamString(107)))
        '' -- End - Selection Criteria ----------------------------

        ' --------------------------------------------------------

        strSql &= " Order By SiHdr.pRowID Desc"

        ds = CommonFxn.GetData(strSql)
        SampleInvoiceListing016 = ds.Tables(0)
    End Function
#End Region

#Region " 011 - Style Library Listing "
    Public Function StyleLibraryListing011() As DataTable
        Dim strQry, strValue As String

        strValue = ""

        strReportName = " Style Library Listing"

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='Mandatory_Enclosures_'").Length > 0 Then
            strValue &= " Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
            "                           Where (e1.ContextType = '11' And e1.ContextID = Itm.pRowID And e1.IsMandatory=1) " & _
            "                   )) + ' Mandatory Enclosure(s)' as Mandatory_Enclosures_, "
        Else
            strValue &= "0 As Mandatory_Enclosures_, "
        End If

        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= " Convert(varchar(10),(Select Count(*) From Enclosures e2 " & _
            "                           Where (e2.ContextType = '11' And e2.ContextID = Itm.pRowID And e2.IsMandatory=0) " & _
            "                   )) + ' Enclosure(s)' as Enclosures_, "
        Else
            strValue &= "0 As Enclosures_, "
        End If

        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
            "                   Where ( (c1.ContextType = '11' And c1.ContextID = Itm.pRowID) ) " & _
            "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
            "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') /* Not Read */ " & _
            "       )) " & _
            " + ' of ' + " & _
            " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
            "                   Where ( (c1.ContextType = '11' And c1.ContextID = Itm.pRowID) ) " & _
            "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If


        ' ==============================================================================================
        strQry = " Select Itm.pRowID As _H_pRowID, ISNULL(Itm.ItemNo,'') As Item_No, " & _
            " Itm.IntroCode as Intro_Code, " & _
            "" & strValue & "" & _
            " Introduced_by = (CASE When Itm.Introby = 0 then 'Self' When Itm.Introby = 1 then 'Customer' " & _
            "      When Itm.Introby = 2 then 'Vendor' Else '' End),  " & _
            " ISNULL(Itm.ItemDescr,'') As Description, " & _
            " ISNULL(GenC.MainDescr,'') As Category, ISNULL(GenSC.MainDescr,'') As Sub_Category," & _
            " ISNULL(Genp.MainDescr,'') As Product, ISNULL(GenSize.MainDescr,'') As Size_Group, " & _
            " " & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) > 0, "Itm.ComposDescr", "ISNULL(GenComp.MainDescr,'')") & " As Composition, " & _
            " ISNULL(GenQuot.MainDescr,'') as Quota_Category, " & _
            " ISNULL(dbo.getItemMaterialDescr(Itm.pRowID),'') As Base_Material, ISNULL(Tna.ProdRoute,'') As Production_Route, " & _
            " ISNULL(ItmMatMst.pRowID,'') As _H_SubRowID, ISNULL(ItmMatMst.ItemNo,'') As Sub_Item_No, " & _
            " ISNULL(ItmMatMst.ItemDescr,'') As Sub_Item_Description, ISNULL(ItmMat.Qty,0) As Sub_Item_Qty, " & _
            " Color_Code = (Case CountSKU.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End), " & _
            " CountSKU.SKUCountSR As Used_in_Sample_Request, CountSKU.SKUCountPO As Used_in_Purchase_Order, " & _
            " CountSKU.SKUCountInsp As Inspected_, CountSKU.SKUCountShip As Shipped_, " & _
            " " & _
            " Itm.StatusDate As Status_Change_On, " & _
            " (Case When Itm.StatusDate is null Then '' " & _
            "       Else (Case When Itm.recEnable=1 Then 'Re-continued ' Else 'Dis-continued ' End) " & _
            "               + ':-'+ISNULL(gdEnable.MainDescr,itm.StatusCancelDescr) " & _
            "   End) As Status_Change_Reason, " & _
            " " & _
            " Item_Image = Case ISNULL(Itm.ImageName,'') When '' Then null Else Rtrim(Ltrim('Community\Images\' + ISNULL(Itm.ImageName,'') )) End, " & _
            " Convert(int,120) as _h_Item_Image_Width, Convert(int,120) as _h_Item_Image_Height,Isnull(Itm.ImageExtn,'') as _h_Item_Image_ReportExtn, " & _
            " " & _
            " ISNULL(Itm.VendorID,'') as VendorID, ISNULL(ven.DisplayName,'') as Vendor, " & _
            " ISNULL(Itm.VendorID2,'') As VendorID2, ISNULL(ven2.DisplayName,'') as Vendor2, " & _
            " ISNULL(Itm.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
            " ISNULL(Itm.DesignerID,'') As DesignerID, ISNULL(CustDesigner.DisplayName,'') as Technician, " & _
            " ISNULL(Itm.HologramNo,'') as HologramNo , ISNULL(Itm.Holoram_User ,'') as Holoram_User  , Itm.Hologram_ExpiryDt , Itm.Hologram_EstablishDt, " & _
            " ISNULL(Itm.ProductManagerID,'') As ProductManagerID, ISNULL(CustProductManager.DisplayName,'') as ProductManager, " & _
            " ISNULL(Itm.BuyerID,'') As BuyerID, ISNULL(CustBuyer.DisplayName,'') as Buyer, " & _
            " ISNULL(Itm.StylistID,'') As StylistID, ISNULL(CustStylist.DisplayName,'') as Stylist, " & _
            "  " & _
            " ISNULL(Itm.IntroCode2, '') As IntroCode2, " & _
            " ISNULL(Itm.ItemBriefDescr,'') as ItemBriefDescr, ISNULL(Itm.HSCode,'') as HSCode," & _
            " ISNULL(Itm.SeasonID,'') As SeasonID, ISNULL(GenSeason.MainDescr,'') As SeasonDescr, " & _
            " ISNULL(Itm.ThemeID,'') As ThemeID, ISNULL(GenTheme.MainDescr,'') As ThemeDescr, " & _
            " ISNULL(Itm.BrandID,'') As BrandID, ISNULL(GenBrand.MainDescr,'') As BrandDescr, " & _
            " ISNULL(Itm.ClassificationID,'') As ClassificationID, ISNULL(GenClass.MainDescr,'') As ClassificationDescr, " & _
            " ISNULL(Itm.FabricationProcedureID,'') As FabricationProcedureID, ISNULL(GenFab.MainDescr,'') As FabricationProcedureDescr, " & _
            " ISNULL(Itm.FunctionID,'') As FunctionID, ISNULL(GenFunction.MainDescr,'') As FunctionDescr, " & _
            " ISNULL(Itm.OriginCountryID,'') As OriginCountryID, ISNULL(GenCountry.MainDescr,'') As OriginCountryDescr, " & _
            " ISNULL(Itm.WashcareDryingID,'') As WashcareDryingID, ISNULL(GenWCareD.MainDescr,'') As WashcareDryingDescr, " & _
            " ISNULL(Itm.WashcareWashingID,'') As WashcareWashingID, ISNULL(GenWCareW.MainDescr,'') As WashcareWashingDescr, " & _
            " ISNULL(Itm.WashcareColorfastnessID,'') As WashcareColorfastnessID, ISNULL(GenWCareC.MainDescr,'') As WashcareColorfastnessDescr, " & _
            " ISNULL(Itm.WashcareCleaningID,'') As WashcareCleaningID, ISNULL(GenWCareCl.MainDescr,'') As WashcareCleaningDescr, " & _
            " ISNULL(Itm.WashcareIroningID,'') As WashcareIroningID, ISNULL(GenWCareI.MainDescr,'') As WashcareIroningDescr,  " & _
            " Itm.recAddDt As Created_on, ISNULL(u1.UserName,'') As Modified_by, Itm.recDt As Modified_on,ISNULL(Itm.LCBM,'') As LCBM, ISNULL(Itm.IPCBM,'') As IPCBM,ISNULL(Itm.OPCBM,'') As OPCBM,ISNULL(Itm.PalletCBM,'') As PalletCBM " & _
            " From ItemMst Itm " & _
            " Inner Join CountSKU on CountSKU.pRowID = Itm.pRowID " & _
            " Left Join GenMst GenP On GenP.pGenRowID = Itm.ProdID And GenP.GenID = '035'" & _
            " Left Join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID = '020'" & _
            " Left Join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID = '015'" & _
            " Left outer join GenMst GenSize On GenSize.pGenRowID = Itm.SizeGroupID" & _
            " Left Join GenMst GenComp On GenComp.pGenRowID = Itm.ComposID And GenComp.GenID = '130' " & _
            " Left Join GenMst GenQuot On GenQuot.pGenRowID = Itm.QCatgID And GenQuot.GenID = '135' " & _
            " Left Join ItemSetMatrix ItmMat On ItmMat.ItemMstID = Itm.pRowID" & _
            " Left Join ItemMst ItmMatMst On ItmMatMst.pRowID = ItmMat.ItemID" & _
            " Left Join TnAMasterRoute Tna On Tna.pRowID = Itm.TnaID " & _
            " Left Join UserMaster u1 on u1.pUserID = Itm.recUser " & _
            " Left Join GenMst gdEnable on gdEnable.pGenRowID = Itm.StatusCancelID " & _
            " Left Join AssoHeader ven on ven.pRowID = itm.VendorID " & _
            " Left Join AssoHeader ven2 on ven2.pRowID = itm.VendorID2 " & _
            " Left outer join GenMst GenSeason On GenSeason.pGenRowID = Itm.SeasonID " & _
            " Left outer join GenMst GenTheme On GenTheme.pGenRowID = Itm.ThemeID " & _
            " Left outer join GenMst GenBrand On GenBrand.pGenRowID = Itm.BrandID " & _
            " Left outer join GenMst GenClass On GenClass.pGenRowID = Itm.ClassificationID " & _
            " Left outer join GenMst GenFunction On GenFunction.pGenRowID = Itm.FunctionID " & _
            " Left outer join GenMst GenFab On GenFab.pGenRowID = Itm.FabricationProcedureID " & _
            " Left outer join GenMst GenCountry On GenCountry.pGenRowID = Itm.OriginCountryID " & _
            " Left outer join GenMst GenWCareD On GenWCareD.pGenRowID = Itm.WashcareDryingID" & _
            " Left outer join GenMst GenWCareW On GenWCareW.pGenRowID = Itm.WashcareWashingID " & _
            " Left outer join GenMst GenWCareC On GenWCareC.pGenRowID = Itm.WashcareColorfastnessID " & _
            " Left outer join GenMst GenWCareCl On GenWCareCl.pGenRowID = Itm.WashcareCleaningID " & _
            " Left outer join GenMst GenWCareI On GenWCareI.pGenRowID = Itm.WashcareIroningID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = Itm.CustomerID " & _
            " Left Join AssoContact CustDesigner On CustDesigner.AssoID = Itm.CustomerID AND CustDesigner.pRowID = Itm.DesignerID " & _
            " Left Join AssoContact CustProductManager On CustProductManager.AssoID = Itm.CustomerID AND CustProductManager.pRowID = Itm.ProductManagerID " & _
            " Left Join AssoContact CustBuyer On CustBuyer.AssoID = Itm.CustomerID AND CustBuyer.pRowID = Itm.BuyerID " & _
            " Left Join AssoContact CustStylist On CustStylist.AssoID = Itm.CustomerID AND CustStylist.pRowID = Itm.StylistID " & _
            " Where 1=1 "

        ' ---- Advance Search -------------------------------------------------------
        ' -- Period ------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2     ' 1 - Date of Creation; 2 - Date of Modification; 0 - All
                strValue = IIf(Val(arrParamString(24)) = 1, "recAddDt", "recDt")
                strQry &= " And Itm." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, Itm." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            Case 3, 4     ' 3 - Date of Discontinued; 2 - Date of Recontinued; 0 - All
                strQry &= " And Itm.StatusDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, Itm.StatusDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                    " And Itm.StatusDate is not null And " & IIf(Val(arrParamString(24)) = 3, "Itm.recEnable=0", "Itm.recEnable=1") & ""
            Case 12         ' 12 - Date Sample Request Recieved
                strQry &= " And Itm.pRowID in (Select sr.ItemID From SampleRqstHdr sr " & _
                    "                           Where sr.ItemID = Itm.pRowID " & _
                    "                               And ISNULL(sr.RqstDt,sr.RecvdDt) >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "                               And DateAdd(d, -1, ISNULL(sr.RqstDt,sr.RecvdDt)) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                    "                           ) "
            Case 22, 42         ' 22 - Date PO Recieved; 42 - Shipped / Target
                strValue = IIf(Val(arrParamString(24)) = 42, "ISNULL(POItemHdr.ShipDt,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))", "ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)")
                strQry &= " And Itm.pRowID in (Select POItemDtl.ItemID From POItemDtl " & _
                    "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "                           Where POItemDtl.ItemID = Itm.pRowID " & _
                    "                               And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "                               And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                    "                           ) "
            Case 52     ' 52 Hologram Expiry Date
                strValue = "Hologram_ExpiryDt"
                strQry &= " And Itm." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, Itm." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ------------------------------

        ' -- Status ------------------------------------
        Select Case Val(arrParamString(25))

            Case 1     ' 1 - Approved
                strQry &= " And Itm.Status = '3' "

            Case 2     ' 2 - Not Approved
                strQry &= " And Itm.Status <> '3' "
            Case 3     ' 3 - Discontinued
                strQry &= " And Itm.recEnable <> 1  and Itm.StatusDate is not null "
            Case 4     ' 2 - Recontinued
                strQry &= " And Itm.recEnable <> 0 and Itm.StatusDate is not null "

            Case 11, 12, 15     ' Sample Request => 11 - Recieved; 12 - In Progress; 15 - Rejected
                If Val(arrParamString(25)) = 15 Then            ' 15 - Rejected
                    strValue = " And Convert(int,sr.Status) in (50,65) "
                ElseIf Val(arrParamString(25)) = 12 Then        ' 12 - In Progress
                    strValue = " And Convert(int,sr.Status) = 20 "
                Else : strValue = ""                            ' 11 - Recieved
                End If
                strQry &= " And Itm.pRowID in (Select sr.ItemID From SampleRqstHdr sr Where sr.ItemID = Itm.pRowID " & strValue & " ) "

            Case 21, 22, 41     ' PO => 21 - Recieved; 22 - In Progress; 41 - Shipped
                If Val(arrParamString(25)) = 41 Then            ' 41 - Shipped
                    strValue = " And POItemHdr.ShipDt is not null "
                ElseIf Val(arrParamString(25)) = 22 Then        ' 22 - In Progress
                    strValue = " And Convert(int,POHdr.Status) in (0,20) And Convert(int,POItemHdr.Status) in (0,20) "
                Else : strValue = ""                            ' 21 - Recieved
                End If

                strQry &= " And Itm.pRowID in (Select POItemDtl.ItemID From POItemDtl " & _
                    "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "                           Where POItemDtl.ItemID = Itm.pRowID " & strValue & " ) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Status ------------------------------

        ' -- Image -------------------------------------
        Select Case Val(arrParamString(26))

            Case 1     ' 1 - Loaded
                strQry &= " And Itm.ImageName <> ''  And Itm.ImageExtn <> '' "

            Case 2     ' 2 - Not Loaded
                strQry &= " And Itm.ImageName = ''  And Itm.ImageExtn = '' "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Image -------------------------------

        ' -- Comments ----------------------------------
        Select Case Val(arrParamString(27))
            Case 1        ' Have comments unread
                strQry &= " And (Select Count(*) from Comment c1 " & _
                    "               Where c1.ContextType = '11' And c1.ContextID = Itm.pRowID " & _
                    "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                                Where cl1.CommentHdrID = c1.pRowID " & _
                    "                                       And cl1.recUser = '" & UserID & "') " & _
                    "           ) > 0 "
            Case 2        ' Have comments
                strQry &= " And (Select Count(pRowID) from Comment c1 " & _
                    " Where c1.ContextType = '11' And c1.ContextID = Itm.pRowID) > 0 "
            Case Else        'All
                ' - DO Nothing
        End Select
        ' -- End - Comments ----------------------------

        ' -- Usage -------------------------------------
        Select Case Val(arrParamString(28))
            Case 1     ' 1 - Not Used
                strQry &= " And CountSKU.SKUCountSR + CountSKU.SKUCountPO + CountSKU.SKUCountInsp + CountSKU.SKUCountShip = 0 "
            Case 2     ' 2 - Used in Sample Request
                strQry &= " And CountSKU.SKUCountSR > 0 "
            Case 3     ' 3 - Used in Purchase Order
                strQry &= " And CountSKU.SKUCountPO > 0 "
            Case 4     ' 4 - Final Inspection Done
                strQry &= " And CountSKU.SKUCountInsp > 0 "
            Case 5     ' 5 - Shupped
                strQry &= " And CountSKU.SKUCountShip > 0 "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Image -------------------------------

        ' -- Color Code --------------------------------
        If Val(arrParamString(29)) > 0 Then
            strQry &= " And CountSKU.ColorID = " & (Val(arrParamString(29)) - 1) & " "
        End If
        ' -- End - Color Code --------------------------


        '------Item Show-------------------
        Select Case Val(arrParamString(30))
            Case 0
                strQry &= " And Itm.ItemShow = '0' "
            Case 1
                strQry &= " And Itm.ItemShow = '1' "
            Case 2
                strQry &= " And Itm.ItemShow = '2' "
            Case Else
                ' DO Nothing
        End Select
        '------End Item Show-------------------

        '------Artworkavlble------------------
        If Val(arrParamString(62)) > 0 Then strQry &= " And isnull(Itm.Artworkavlble,'') <> '' "
        '------Artworkavlble------------------

        '------Sampleavlble------------------
        If Val(arrParamString(63)) > 0 Then strQry &= " And isnull(Itm.Sampleavlble,'') <> '' "
        '------Sampleavlble-------------------

        '------Hologram Missing------------------
        If Val(arrParamString(65)) > 0 Then strQry &= " And isnull(Itm.HologramNo,'') = '' "
        '------Hologram Missing------------------

        ' -- Selection Criteria ------------------------
        ' Customer
        strValue = " ( Itm.CustomerID ##WHERE## " & _
                "       OR Itm.pRowID in (Select rl.ItemID From vuwItemMstEx rl Where rl.ItemID = Itm.pRowID AND rl.CustomerID ##WHERE## ) " & _
                "    ) "
        strQry &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(81)))

        'DepartMent
        strValue = " ( Itm.pRowID in ( Select ItemID from poitemhdr Inner Join PoHdr on PoHdr.pRowID=PoitemHdr.POID where PoHdr.DeptID  ##WHERE##  Union Select ItemID from SampleRqstHdr where CustDeptID ##WHERE## ) " & _
                "    ) "
        strQry &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(82)))

        ' Vendor
        strValue = " ( Itm.VendorID ##WHERE## Or Itm.VendorID2 ##WHERE## " & _
                "       OR Itm.pRowID in (Select rl.ItemID From vuwItemMstEx rl Where rl.ItemID = Itm.pRowID AND rl.VendorID ##WHERE## ) " & _
                "    ) "
        strQry &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(83)))

        'Category
        strQry &= FrontObject.GetMultiSelectionHelp("GenC.pGenRowID", Trim(arrParamString(84)))
        ' strQry &= FrontObject.GetMultiSelectionHelp("Itm.CatgID", Trim(arrParamString(84)))

        'Sub Category
        strQry &= FrontObject.GetMultiSelectionHelp("Itm.SubCatgID", Trim(arrParamString(85)))

        'Product
        strQry &= FrontObject.GetMultiSelectionHelp("Itm.ProdID", Trim(arrParamString(86)))

        ' Collection
        strQry &= FrontObject.GetMultiSelectionHelp("col.CollectionID", Trim(arrParamString(87)), _
                      "Itm.pRowID in (Select ItemID From ItemCollection col inner join ItemMst Itm on Itm.pRowID=col.ItemID where 1=1 ##WHERE## )")

        ' Size Group
        strQry &= FrontObject.GetMultiSelectionHelp("Itm.SizeGroupID", Trim(arrParamString(88)))

        ' Composition
        strQry &= FrontObject.GetMultiSelectionHelp("Itm.ComposID", Trim(arrParamString(89)))

        ' Quota Category
        strQry &= FrontObject.GetMultiSelectionHelp("Itm.QCatgID", Trim(arrParamString(90)))

        ' Season
        strQry &= FrontObject.GetMultiSelectionHelp("Itm.SeasonID", Trim(arrParamString(91)))

        ' Theme
        strQry &= FrontObject.GetMultiSelectionHelp("Itm.ThemeID", Trim(arrParamString(92)))

        ' Brand
        strQry &= FrontObject.GetMultiSelectionHelp("Itm.BrandID", Trim(arrParamString(93)))

        ' Classification
        strQry &= FrontObject.GetMultiSelectionHelp("Itm.ClassificationID", Trim(arrParamString(94)))
        ' -- End - Selection Criteria ------------------

        'Order By
        strQry &= " Order by "
        If Val(arrParamString(64)) > 0 Then strQry &= "Itm.recAddDt Desc, "

        strQry &= "Itm.pRowID, ItmMatMst.pRowID "

        ds = CommonFxn.GetData(strQry)
        Return ds.Tables(0)
    End Function
    Public Function POTestReportForAStyle011T() As DataTable
        Dim strSql, strValue As String

        strReportName = "Test Reports"

        ' == Base Query ================================================================================
        strSql = " Select itm.ItemNo As _h_Item_No, itm.ItemDescr As _h_Item_Description, " & _
            " TR.FileExtn As _h_FileExtn, " & _
            " TR.TestReportName As Test_Report_Name, " & _
            " TR.TestDt As Test_Date, TR.ValidUpto As Validity_, " & _
            " Test_Status = (Case TR.TestStatus When 1 Then 'Fail' Else 'Pass' End), " & _
            " ISNULL(gdActivity.MainDescr,'') As Activity_, " & _
            " Cust.DisplayName As Customer_, Ven.DisplayName As Vendor_, ISNULL(gdDept.MainDescr,'') As Departmnet_, " & _
            " TR.pRowID As _h_TestReportRowID, POTnA.pRowID As _H_POTnARowID " & _
            " From POTnATesting TR " & _
            " Inner Join  POTnA on POTnA.pRowID = TR.POTnARowID " & _
            " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdActivity on gdActivity.pGenRowID = POTnA.ActivityID " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
            " Where 1=1 "
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        ' -- Item ------------------------------------------------
        If Trim(arrParamString(80)) <> "" Then strSql &= " And POItemDtl.ItemID = '" & Trim(arrParamString(80)) & "' "
        ' -- End - Item ------------------------------------------
        '' == End - Advance Search ======================================================================

        ''Order By
        strSql &= "Order By Activity_, Test_Date Desc"

        '---------------------------------------------------------------------------------

        ds = CommonFxn.GetData(strSql)
        If ds.Tables(0).Rows.Count > 0 Then
            strReportName = "Test Reports - " & FrontObject.removeZeros(ds.Tables(0).Rows(0).Item("_h_Item_No"), 2)
        End If

        POTestReportForAStyle011T = ds.Tables(0)
    End Function
#End Region

#Region " 403026000 - Requisition Listing "
    Public Function RequisitionListing403026000() As DataTable
        Dim strQry, strValue As String

        strValue = ""

        strReportName = " Requisition Listing"
        ' ==============================================================================================
        strQry = " Select hdr.pRowID, hdr.recAddDt, " & _
            " Case hdr.Status When 0 Then 'Open' When 70 Then 'Approved' When 50 Then 'Cancelled' Else '' End As StatusDesc, " & _
            " hdr.ReqNo, hdr.recDt, um.UserName As recUserName, ISNULL(hdr.Remarks,'') As Remarks, " & _
            " hdr.Status, hdr.ReqDate ,ISNULL(itm.ItemDescr,mat.Level1) As ItemDescr,  " & _
            " dtl.Qty, ISNULL(dtl.Material,'') As Material, ISNULL(dtl.Size,'') As Size, ISNULL(dtl.Color,'') As Color,ref.pRowID, ref.POID, " & _
            " ref.Qty as PO_Qty, 1 As IsSelected, POHdr.BuyerPONo, ref.RequisitionDtlID " & _
            " From RequisitionHdr hdr " & _
            " Inner Join UserMaster um On um.pUserID = hdr.recUser " & _
            " Left Join RequisitionDtl dtl on  hdr.pRowID=dtl.RequisitionHdrID " & _
            " Left Join ItemMst itm On itm.pRowID = dtl.ItemID And dtl.Type = 'I'" & _
            " Left Join MaterialMst mat On mat.pRowID = dtl.ItemID And dtl.Type = 'M'" & _
            " Left Join RequisitionDtl_Reference ref on dtl.pRowId = ref.RequisitionDtlID " & _
            " Left Join POHdr On POHdr.pRowID = ref.POID " & _
            " Where 1=1 "

        Select Case Val(arrParamString(26))
            Case 99             ' All
                ' DO Nothing            
            Case Else
                If Trim(arrParamString(26)) <> "" Then strQry &= " And hdr.Status = " & Val(arrParamString(26)) & " "
        End Select

        ' --- Search -------------------------------------------------------
        If Trim(arrParamString(49)) <> "" Then
            strValue = Trim(arrParamString(48))
            strQry &= " And (hdr.ReqNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                       " Or ISNULL(hdr.Remarks,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                       " Or ISNULL(itm.ItemDescr,mat.Level1) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                       " Or ISNULL(dtl.Material,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                       " Or ISNULL(dtl.Size,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                       " Or ISNULL(dtl.Color,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                       "   ) "

        End If

        ' --- Period -------------------------------------------------------
        If (Val(arrParamString(24)) = 2) Then
            strQry &= " And hdr.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                " And DateAdd(d, -1, hdr.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "
        End If

        ds = CommonFxn.GetData(strQry)
        Return ds.Tables(0)
    End Function
#End Region

#Region " 110 - Generate - Material Listing "
    Public Function MaterialListing110(ByVal strItemCatgID As String, ByVal strCatgDescr As String) As DataTable
        Dim intLoop As Integer
        Dim strQry As String

        strReportName = IIf(Trim(strCatgDescr) = "", "Material", Trim(strCatgDescr)) & " Listing"
        ' -- Load Material -------------------------------------------------------------
        strQry = "Select * From CategoryMst Where CategoryID = '" & strItemCatgID & "' " & _
            "   " & Chr(253) & "Select '' As _H_RowID, 'No Data' As NOData "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return ds.Tables(1)
        ' -- Load Material -------------------------------------------------------------
        strQry = "Select ISNULL(mm.pRowID,'') As _H_RowID, ISNULL(mm.ItemNo,'') As Item_Code, "
        For intLoop = 1 To 50
            If Not IsDBNull(ds.Tables(0).Rows(0).Item("Level" & intLoop)) Then
                strQry &= " ISNULL(mm.Level" & intLoop & ",'') as '" & Replace(ds.Tables(0).Rows(0).Item("Level" & intLoop), "'", "''") & "', "
            End If
        Next
        strQry &= " Unit_ = (Case ISNULL(gdUnit.Abbrv,'') when '' Then ISNULL(gdUnit.MainDescr,'') Else ISNULL(gdUnit.Abbrv,'') End) " & _
            " From MaterialMst mm " & _
            " Left Join gdUnit on gdUnit.pGenRowID = mm.PurchUnitID " & _
            " Where mm.CategoryID = '" & strItemCatgID & "' " & _
            " Order by mm.Level1 "

        ds = CommonFxn.GetData(strQry)
        MaterialListing110 = ds.Tables(0)
    End Function
#End Region

#Region " 016 - Generate - SR Listing "
    Public Function SRListing016() As DataTable
        Dim strSql, strValue, strValue1, strSelectedActivityList As String
        Dim intColLoop, intRowLoop As Integer
        Dim dtRep As DataTable
        Dim IsAbbrv As Boolean

        strReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Listing"
        IsAbbrv = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~55")) > 0

        ' == Build Technical Specification & Activity Columns ==========================================
        strSelectedActivityList = GetSelectedActivityList("011")

        '' Load Technical Specs
        strSql = "Select MainID From sysData22 Where GenID = '12' Order by MainID "

        '' Load Activities - As Selected
        strSql &= "       " & Chr(253) & "        " & _
            " Select pGenRowID From GenMst " & _
            " Where GenID = '047' And recEnable = 1 "
        If Trim(strSelectedActivityList) <> "" Then
            strSql &= " And pGenRowID in (" & Trim(strSelectedActivityList) & ")"
        Else : strSql &= " And numVal2 = 1 "
        End If
        strSql &= " Order by pGenRowID "
        ds = CommonFxn.GetData(strSql)

        strValue = ""
        ' Technical Specification
        For intColLoop = 0 To ds.Tables(0).Rows.Count - 1
            strValue &= " Space(1000) As TSPC_" & ds.Tables(0).Rows(intColLoop).Item("MainID") & ", "
        Next

        ' Activity
        For intColLoop = 0 To ds.Tables(1).Rows.Count - 1
            strValue &= " Convert(datetime,null) As TGT_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(datetime,null) As ACT_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(datetime,null) As StartTGT_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(datetime,null) As StartACT_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(int,0) As DAY_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(int,0) As DAYS_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(20),'') As STT_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(int,0) As TRC_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(max), null) As TRL_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(int,0) As AFC_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(max), null) As AFL_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(max), null) As TnA_Color_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(max), null) As TnA_Component_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(max),'') As Remarks_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(20),null) As _h_StartTGT_COLOR_STAT_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(20),null) As _h_TGT_COLOR_STAT_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(20),null) As _h_StartACT_COLOR_STAT_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(20),null) As _h_ACT_COLOR_STAT_" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(char(10),'') As _h_SmplTnA_RowID" & ds.Tables(1).Rows(intColLoop).Item("pGenRowID") & ", "
        Next
        ' ==============================================================================================

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='No_Of_PO_Received'").Length > 0 Then
            strValue &= "No_Of_PO_Received = (Select Count(DISTINCT POID) from POItemHdr Where POItemHdr.ItemID = SR.ItemID), "
        Else : strValue &= "0 As No_Of_PO_Received, "
        End If

        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= "cast((Select Count(*) from Enclosures e1 Where e1.ContextType = '61' And e1.ContextID = SR.pRowID) as varchar(10)) + ' Enclosure(s)' as Enclosures_ , "
        Else
            strValue &= " 'NO Enclosure(s)' As Enclosures_, "
        End If

        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= " cast((Select Count(*) from Comment c1 " & _
                " Where c1.ContextType = '61' And c1.ContextID = SR.pRowID " & _
                " /* Comment Not Read by User */ " & _
                " And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                " Where(cl1.CommentHdrID = c1.pRowID) " & _
                            " And cl1.recUser = '" & UserID & "') " & _
                " /* Comment have No Attention or Me as Attention */ " & _
                " And ( " & _
                            " ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
                " OR " & _
                            " ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & UserID & "') )  " & _
                " ) )  as varchar(10)) " & _
                " + ' of ' + " & _
                " cast ((Select Count(pRowID) from Comment c1 " & _
                " Where c1.ContextType = '61' And c1.ContextID = SR.pRowID) as varchar(10)) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If
        '===============================================================================================

        ' == Base Query ================================================================================
        strSql = " Select SR.pRowID As SR_No, ISNULL(seas.MainDescr,'') As Season_, SR.Remarks, SR.Status As Status, " & _
            " Season_When_Order_Expected = (CASE WHEN ISNULL(SR.POSeasonID,'') = '' Or ISNULL(SR.POSeasonID,'') = ISNULL(SR.SeasonID,'') THEN '' ELSE ISNULL(POSeas.MainDescr,'') END), " & _
            " SR.SampleStatusDescr As Sampling_Status, " & _
            " SR.RqstDT As Sample_Request_Date, SR.ReqdDt As Required_by, ISNULL(gdSampleType.MainDescr,'') As Sample_Type, " & _
            " ISNULL(SR.SampleSubRefID,'') As SampleSubRefID, ISNULL(SR.SampleRefOrderNo,'') As SampleRefOrderNo, " & _
            IIf(IsAbbrv, " CASE WHEN ISNULL(Cust.Abbrv,'') = '' THEN ISNULL(Cust.DisplayName,'') ELSE  ISNULL(Cust.Abbrv,'') END ", " ISNULL(Cust.DisplayName,'')") & " as Customer, " & _
            IIf(IsAbbrv, " CASE WHEN ISNULL(Ven.Abbrv,'') = '' THEN ISNULL(Ven.DisplayName,'') ELSE  ISNULL(Ven.Abbrv,'') END ", " ISNULL(Ven.DisplayName,'')") & " as Vendor, " & _
            " " & _
            " ISNULL(GenTheme.MainDescr,'') As ThemeDescr, ISNULL(ven2.DisplayName,'') as Vendor2, " & _
            " ISNULL(ItemMst.DesignerID,'') As DesignerID, ISNULL(CustDesigner.DisplayName,'') as Technician, " & _
            " ISNULL(ItemMst.ProductManagerID,'') As ProductManagerID, ISNULL(CustProductManager.DisplayName,'') as Product_Manager, " & _
            " ISNULL(team.TeamDescr,'') As Team_, ISNULL(mrST.UserName,'') as M_R, " & _
            " ISNULL(umDesigner.UserName,'') As Designer_Name, " & _
            " ItemMst.ItemNo As Item_Code, " & _
            " " & strValue & " " & _
            " Convert(varchar(max), null) As Sample_Colors, " & _
            " Convert(varchar(max), null) As Sample_Components, Convert(varchar(max), null) As Sample_Price_Quotes, " & _
            " ISNULL(GenColor.MainDescr,'') As Color_, ISNULL(GenSizeGroup.MainDescr,'') As SizeGroup_, ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As Size_, " & _
            " ISNULL(SR.CustRefNo,'') As Customer_Item_Reference, ISNULL(SR.VenRefNo,'') As Vendor_Item_Reference, ISNULL(SR.CustRefNo2,'') As Article_No, " & _
            " ISNULL(GenFab.MainDescr,'') As FabricationProcedureDescr,  " & _
            " SR.ItemDescr As Item_Description, SR.SQty As Qty_to_Sample, SR.DispatchedQty As Qty_Dispatched, " & _
            " ISNULL(dbo.getItemMaterialDescr(ItemMst.pRowID),'') As Primary_Base_Material, " & _
            " ISNULL(mmSB.ItemDescr,'') As Secondary_Base_Material, " & _
            " Target_Price = LTRIM((Case When ISNULL(sRate.TargetCost, 0) > 0 " & _
            "                       Then (Case LTRIM(RTRIM(ISNULL(curr.Abbrv,''))) " & _
            "                                   When '' Then LTRIM(RTRIM(ISNULL(curr.MainDescr,''))) " & _
            "                                   Else LTRIM(RTRIM(ISNULL(curr.Abbrv,''))) End) " & _
            "                            +' '+ LTRIM(RTRIM(Str(ISNULL(sRate.TargetCost, 0),12,3))) " & _
            "                       Else '' End)), " & _
            " Quoted_Price = LTRIM((Case When ISNULL(sRate.QuotedPrice, 0) > 0 " & _
            "                       Then (Case LTRIM(RTRIM(ISNULL(priceT.Abbrv,''))) " & _
            "                                   When '' Then LTRIM(RTRIM(ISNULL(priceT.MainDescr,''))) " & _
            "                                   Else LTRIM(RTRIM(ISNULL(priceT.Abbrv,''))) End) " & _
            "                           +' '+(Case LTRIM(RTRIM(ISNULL(curr.Abbrv,''))) " & _
            "                                   When '' Then LTRIM(RTRIM(ISNULL(curr.MainDescr,''))) " & _
            "                                   Else LTRIM(RTRIM(ISNULL(curr.Abbrv,''))) End) " & _
            "                           +' '+ LTRIM(RTRIM(Str(ISNULL(sRate.QuotedPrice, 0),12,3))) " & _
            "                       Else '' End)), " & _
            " Volume_Slab = LTRIM((Case When ISNULL(sRate.QtyVolume, 0) > 0 " & _
            "                       Then ISNULL(sRate.QtyVolDescr, '') +' '+ LTRIM(RTRIM(STR(ISNULL(sRate.QtyVolume, 0),10))) " & _
            "                       Else '' End)), " & _
            " " & _
            " Currency = (CASE WHEN ISNULL(Curr.Abbrv,'') <> '' THEN ISNULL(Curr.Abbrv,'') ELSE ISNULL(Curr.MainDescr,'') END), " & _
            " PriceTerm = (CASE WHEN ISNULL(PriceT.Abbrv,'') <> '' THEN ISNULL(PriceT.Abbrv,'') ELSE ISNULL(PriceT.MainDescr,'') END), " & _
            " PaymentTerm = (CASE WHEN ISNULL(PayT.Abbrv,'') <> '' THEN ISNULL(PayT.Abbrv,'') ELSE ISNULL(PayT.MainDescr,'') END), " & _
            " " & _
            " ISNULL(Dept.MainDescr,'') as Department, " & _
            " ISNULL(buyer.DisplayName,'') as Buyer, " & _
            " ISNULL(merch.DisplayName,'') as Vendor_Contact, " & _
            " ISNULL(teamCo.UserName,'') As Coordinator, ISNULL(qrST.UserName,'') as Q_R, " & _
            " ISNULL(lrST.UserName,'') as L_R, ISNULL(qpaST.UserName,'') as Q_P_A, " & _
            " " & _
            " ISNULL(SR.SmplDescr,'') As Sample_Specifications, " & _
            " Sample_Dimensions = (Case LTRIM(RTRIM(SR.SmplDimn)) When '' Then '' Else Substring(SR.SmplDimn,3,100) " & _
            "               +' '+ (Case Substring(SR.SmplDimn,1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " Sample_Barcode = lTrim(RTrim((Case lTrim(RTrim(SR.SmplUPCValue)) When '' Then '' " & _
            "               Else lTrim(RTrim(Sr.SmplUPC)) +' '+ lTrim(RTrim(SR.SmplUPCValue)) End))), " & _
            " Sample_Item_CBM = (Case When ISNULL(SR.SmplCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(SR.SmplCBM,0),12,3))) Else '' End), " & _
            " Sample_Item_Weight = (Case When ISNULL(SR.SmplWeight,0) > 0 Then lTrim(RTrim(Str(ISNULL(SR.SmplWeight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(SR.SmplWeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " Item_Barcode = lTrim(RTrim((Case lTrim(RTrim(SR.UPCValue)) When '' Then '' " & _
            "               Else lTrim(RTrim(ISNULL(SR.UPC,''))) +' '+ lTrim(RTrim(ISNULL(SR.UPCValue,''))) End))), " & _
            " " & _
            " ISNULL(SR.IDescr,'') As Item_Specifications, " & _
            " Item_Dimensions = (Case LTRIM(RTRIM(SR.IDimn)) When '' Then '' Else Substring(SR.IDimn,3,100) " & _
            "               +' '+ (Case Substring(SR.IDimn,1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(SR.ICBM,0) As Item_CBM, " & _
            " Item_Weight = (Case When ISNULL(SR.IWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(SR.IWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(SR.SmplWeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " ISNULL(SR.ItQtyContainer1,0) As Item_Loadability_20_FT_Container, " & _
            " ISNULL(SR.ItQtyContainer2,0) As Item_Loadability_40_FT_Container, " & _
            " ISNULL(SR.ItQtyContainer3,0) As Item_Loadability_40_HQ_Container, " & _
            " ISNULL(SR.ItQtyContainer4,0) As Item_Loadability_45_FT_Container, " & _
            " " & _
            " SR.IPDescr As Inner_Pack_Specifications, " & _
            " Inner_Pack_Dimensions = (Case LTRIM(RTRIM(SR.IPDimn)) When '' Then '' Else Substring(SR.IPDimn,3,100) " & _
            "               +' '+ (Case Substring(SR.IPDimn,1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(SR.IPQty,0) As No_of_Items_per_Inner_Pack, ISNULL(SR.IPCBM,0) As Inner_Pack_CBM, " & _
            " Inner_Pack_Weight = (Case When ISNULL(SR.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(SR.IPWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(SR.SmplWeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Inner_Pack_Barcode = lTrim(RTrim((Case lTrim(RTrim(SR.InnerBarcodeValue)) When '' Then '' " & _
            "               Else lTrim(RTrim(Sr.InnerBarcode)) +' '+ lTrim(RTrim(SR.InnerBarcodeValue)) End))), " & _
            " Inner_Pack_Loadability_20_FT_Container = (Case When ISNULL(SR.IPQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer1,0)) / ISNULL(SR.IPQty,0) Else 0 End), " & _
            " Inner_Pack_Loadability_40_FT_Container = (Case When ISNULL(SR.IPQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer2,0)) / ISNULL(SR.IPQty,0) Else 0 End), " & _
            " Inner_Pack_Loadability_40_HQ_Container = (Case When ISNULL(SR.IPQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer3,0)) / ISNULL(SR.IPQty,0) Else 0 End), " & _
            " Inner_Pack_Loadability_45_FT_Container = (Case When ISNULL(SR.IPQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer4,0)) / ISNULL(SR.IPQty,0) Else 0 End), " & _
            " " & _
            " ISNULL(sysMP.MainDescr,'') As Master_Pack_Type, " & _
            " Master_Pack_Dimensions = (Case LTRIM(RTRIM(SR.OPDescr)) When '' Then '' Else Substring(SR.OPDescr,3,100) " & _
            "               +' '+ (Case Substring(SR.OPDescr,1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " Master_Pack_Barcode = lTrim(RTrim((Case lTrim(RTrim(SR.MstPackBarcodeValue)) When '' Then '' " & _
            "               Else lTrim(RTrim(Sr.MstPackBarcode)) +' '+ lTrim(RTrim(SR.MstPackBarcodeValue)) End))), " & _
            " ISNULL(SR.OPQty,0) As No_of_Items_per_Master_Pack, ISNULL(SR.OPCBM,0) As Master_Pack_CBM, " & _
            " Master_Pack_Weight = (Case When ISNULL(SR.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(SR.OPWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(SR.SmplWeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Master_Pack_Loadability_20_FT_Container = (Case When ISNULL(SR.OPQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer1,0)) / ISNULL(SR.OPQty,0) Else 0 End), " & _
            " Master_Pack_Loadability_40_FT_Container = (Case When ISNULL(SR.OPQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer2,0)) / ISNULL(SR.OPQty,0) Else 0 End), " & _
            " Master_Pack_Loadability_40_HQ_Container = (Case When ISNULL(SR.OPQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer3,0)) / ISNULL(SR.OPQty,0) Else 0 End), " & _
            " Master_Pack_Loadability_45_FT_Container = (Case When ISNULL(SR.OPQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer4,0)) / ISNULL(SR.OPQty,0) Else 0 End), " & _
            " " & _
            " SR.PalletDescr As Pallet_Specifications, " & _
            " Pallet_Dimensions = (Case LTRIM(RTRIM(SR.PalletDimn)) When '' Then '' Else Substring(SR.PalletDimn,3,100) " & _
            "               +' '+ (Case Substring(SR.PalletDimn,1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(SR.PalletQty,0) As No_of_Items_per_Pallet, ISNULL(SR.PalletCBM,0) As Pallet_CBM, " & _
            " Pallet_Weight = (Case When ISNULL(SR.PalletWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(SR.PalletWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(SR.SmplWeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Pallet_Barcode = lTrim(RTrim((Case lTrim(RTrim(SR.PalletBarcodeValue)) When '' Then '' " & _
            "               Else lTrim(RTrim(Sr.PalletBarcode)) +' '+ lTrim(RTrim(SR.PalletBarcodeValue)) End))), " & _
            " Pallet_Loadability_20_FT_Container = (Case When ISNULL(SR.PalletQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer1,0)) / ISNULL(SR.PalletQty,0) Else 0 End), " & _
            " Pallet_Loadability_40_FT_Container = (Case When ISNULL(SR.PalletQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer2,0)) / ISNULL(SR.PalletQty,0) Else 0 End), " & _
            " Pallet_Loadability_40_HQ_Container = (Case When ISNULL(SR.PalletQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer3,0)) / ISNULL(SR.PalletQty,0) Else 0 End), " & _
            " Pallet_Loadability_45_FT_Container = (Case When ISNULL(SR.PalletQty,0) > 0 Then Convert(float, ISNULL(SR.ItQtyContainer4,0)) / ISNULL(SR.PalletQty,0) Else 0 End), " & _
            " " & _
            " SR.VendorTargetDt As Vendor_Target, SR.TnAEndDt As Sampling_End_Date, " & _
            " SR.PaddingDays As Padding_Days, SR.TnADays As Sampling_Days_Standard, " & _
            " SR.RecvdDt As Original_Request_Receipt, " & _
            " SR.SmplCost As Smpl_Cost, SR.ExpOrderQty As Exp_Order_Qty, " & _
            " SR.ExpOrderValue As Exp_Order_Value, SR.ExpOrderDt As Exp_Order_Date, " & _
            " SR.ExpOrderShipDt As Exp_Order_ShipDate," & _
            " Sample_Status = (Case SR.Status When '65' Then 'Dropped' " & _
            "           When '50' Then 'Archieved' " & _
            "           When '20' Then 'Approved' " & _
            "           Else 'Open' " & _
            "       End), SR.recStatusDt As Status_Date, " & _
            " ISNULL(umAdd.UserName,'') As Created_by, SR.recAddDt As Created_on, " & _
            " ISNULL(um.UserName,'') As Modified_by, SR.recDt As Modified_on, " & _
            " ISNULL((Select Top 1 ft.FileIcon " & _
            "               From FileTypes ft  " & _
            "           Where ft.FileExtn = Upper(SRI.ImageExtn)),'') As _h_FileIcon_ , " & _
            " SRI.pRowID as _h_ImageProwID,ISNULL(SRI.Title,'') as _h_Image_Name, " & _
            " Image = Rtrim(Ltrim('\Output\SRImage\' + SRI.ImageName))," & _
            " convert(numeric,120) as _h_Image_width ,convert(numeric,120) as _h_Image_Height, " & _
            " SRI.ImageExtn as _h_ReportExtn,   " & _
            " ISNULL(SR.SRCancelReasonID,'') As _h_SRCancelReasonID," & _
            " Case  when SR.Status='65' then ISNULL(gdCancelReasonSR.MainDescr,SR.SRCancelReasonDescr)" & _
            "           Else ISNULL(gdRecontinueReasonSR.MainDescr,SR.SRCancelReasonDescr) End as SR_Status_Change_Reason," & _
            " Case when ISNULL(gdCancelReasonSR.MainDescr,ISNULL(gdRecontinueReasonSR.MainDescr,SR.SRCancelReasonDescr)) <>'' then SR.recstatusdt " & _
            "           Else null End as Status_Change_Date, " & _
            " '' As JointID, '' As SubTeamID, "

        If CommonFxn.User.ContactType = 1 Then          ' Customer
            strSql &= " (Case ISNULL(SR.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode "
        ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
            strSql &= " (Case ISNULL(SR.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode "
        Else
            strSql &= " ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.SubTeamID in (SR.TeamID, SR.MRTeam, ISNULL(SR.QRID, ''), ISNULL(SR.QPAID,''), ISNULL(SR.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') As TeamMode "
        End If

        '-----------------------------------------------------------

        strSql &= " From SampleRqstHdr SR " & _
            " Left Join SampleRqstRate sRate on sRate.pRowID = SR.SRRateRowID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = SR.CustomerID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = SR.VendorID " & _
            " Left Join AssoHeader ven2 on ven2.pRowID = SR.VendorID2 " & _
            " Left Join AssoContact buyer On buyer.pRowID = SR.CustBuyerID " & _
            " Left Join AssoContact merch On merch.pRowID = SR.VenMerchID " & _
            " Left Join TeamHdr team on team.pRowID = SR.TeamID " & _
            " Left Join UserMaster teamCo on teamCo.pUserID = team.CoUserID " & _
            " Left Join SubTeamHeader mrST on mrST.pRowID = SR.MRTeam " & _
            " Left Join SubTeamHeader qrST on qrST.pRowID = SR.QRID " & _
            " Left Join SubTeamHeader lrST on lrST.pRowID = SR.LRID " & _
            " Left Join SubTeamHeader qpaST on qpaST.pRowID = SR.QPAID "
        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2 Then
            strSql &= " Left Join SubTeamDetail umDesigner on umDesigner.pRowID = SR.DesignerTeamID "
        Else
            strSql &= " Left Join SubTeamHeader umDesigner on umDesigner.pRowID = SR.DesignerID "
        End If
        strSql &= " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
            "            And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SR.CustDeptID " & _
            " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
            " Left Join ItemMst ItemMst On ItemMst.pRowID = SR.ItemID " & _
            " Left outer join GenMst GenTheme On GenTheme.pGenRowID = ISNULL(SR.ThemeID,ItemMst.ThemeID) " & _
            " Left outer join GenMst GenFab On GenFab.pGenRowID = ItemMst.FabricationProcedureID " & _
            " Left outer join GenMst GenSizeGroup On GenSizeGroup.pGenRowID = ItemMst.SizeGroupId " & _
            " Left Join GenSizeGroupMst On GenSizeGroupMst.pRowID = SR.SizeID " & _
            " Left Join GenMst GenColor On GenColor.pGenRowID = SR.ColorID " & _
            " Left Join vwMaterialMst mmSB on mmSB.pRowID = SR.SBaseMaterial " & _
            " Left Join GenMst seas On seas.pGenRowID = SR.SeasonID " & _
            " Left Join GenMst POSeas On POSeas.pGenRowID = SR.POSeasonID " & _
            " Left Join GenMst curr On curr.pGenRowID = SR.CurrencyID " & _
            " Left Join GenMst priceT On priceT.pGenRowID = SR.PriceTermID " & _
            " Left Join GenMst payT On payT.pGenRowID = SR.PaymentTermID " & _
            " Left Join GenMst gdSampleType On gdSampleType.pGenRowID = SR.SampleTypeID " & _
            " Left Join GenMst gdCancelReasonSR On gdCancelReasonSR.GenID = '340' And gdCancelReasonSR.pGenRowID = SR.SRCancelReasonID " & _
            " Left Join GenMst gdRecontinueReasonSR On  gdRecontinueReasonSR.pGenRowID = SR.SRCancelReasonID " & _
            " Left join sysData22 sysMP On sysMP.GenID = '40' And sysMP.MainID = SR.MPType " & _
            " Left Join UserMaster um on um.pUserID = SR.recUser " & _
            " Left Join UserMaster umAdd on umAdd.pUserID = SR.recAddUser " & _
            " Left join SampleRqstImage SRI on SRI.SRID=SR.pRowID  " & _
            "               and (Case When SRI.pRowID = SR.SRImageRowID Then 1 Else 0 End)=1 " & _
            " Left Join AssoContact CustDesigner On CustDesigner.AssoID = ItemMst.CustomerID AND CustDesigner.pRowID = ItemMst.DesignerID  " & _
            " Left Join AssoContact CustProductManager On CustProductManager.AssoID = ItemMst.CustomerID AND CustProductManager.pRowID = ItemMst.ProductManagerID "


        strSql &= " Where 1=1 "

        If ContactType = 1 Then          ' Customer
            strSql &= " And SR.CustomerID = '" & ContactID & "' "
            If Trim(AssoContactID) <> "" Then strSql &= " And SR.CustBuyerID = '" & Trim(AssoContactID) & "' "
        ElseIf ContactType = 2 Then      ' Vendor
            strSql &= " And SR.VendorID = '" & ContactID & "' "
            If Trim(AssoContactID) <> "" Then strSql &= " And SR.VenMerchID = '" & Trim(AssoContactID) & "' "
        ElseIf Val(arrParamString(25)) <> 49 Then
            strSql &= "   And Convert(int,ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+SR.TeamID, '01|'+SR.MRTeam, '02|'+ISNULL(SR.LRID, ''), '03|'+ISNULL(SR.QRID,''), '04|'+ISNULL(SR.QPAID, '')) ) " & _
                "           And UserTeams.UserID = '" & UserID & "'),'-1')) >= 0 "
        End If

        If Val(arrParamString(25)) <> 49 Then strSql &= " AND ISNULL(SR.MRTeam,'') <> '' "
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        ' -- SR Statistical MIS Filter ---------------------------
        strSql &= SRListing16_GetSR_MISFilter(arrParamString(10))
        ' --------------------------------------------------------

        ' ------ Activity Filter ---------------------------------
        If Trim(arrParamString(20)) <> "" AndAlso InStr("__41__49__", "_" & Val(arrParamString(25)) & "_") < 1 Then
            strValue = " SR.pRowID in (Select TnA.SRID From SmplTnA TnA " & _
                    "   Where TnA.SRID = SR.pRowID ##WHERE##) "
            strSql &= POFxn.GetActivityCriteriaFilter(arrParamString(20), strValue, 0)
        End If
        ' --------------------------------------------------------

        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4, 5, 98, 99           ' 1 - Request Date; 2 - Original Request Date; 3 - Required By Date; 4 - Vendor's Target Date; 5 - T & A End Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 5, "TnAEndDt", IIf(Val(arrParamString(24)) = 4, "VendorTargetDt", IIf(Val(arrParamString(24)) = 3, "ReqdDt", IIf(Val(arrParamString(24)) = 2, "RecvdDt", "RqstDt"))))))
                strSql &= " And SR." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, SR." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 41, 42                         ' 41 - Order Projection; 42 - Shipment Projection
                strValue = IIf(Val(arrParamString(24)) = 42, "ExpOrderShipDt", "ExpOrderDt")
                If Trim(arrParamString(2)) <> "" Then strSql &= " And SR." & strValue & " is not null AND SR." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                If Trim(arrParamString(3)) <> "" Then strSql &= " And SR." & strValue & " is not null AND DateAdd(d, -1, SR." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case 81, 82                         ' 81 - Approved; 82 - Archieved
                strValue = IIf(Val(arrParamString(24)) = 82, "'50', '65'", "'20'")
                strSql &= " And SR.Status in (" & strValue & ") " & _
                    "       And SR.recStatusDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, SR.recStatusDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""

            Case 30, 50                         ' Activity Target/Actual: 30/50 - Any Activity
                strValue = IIf(Val(arrParamString(24)) < 50, "SmplTnA.EstimatedDt", "ISNULL(SmplTnA.ActualDt,SmplTnA.StartActualDt)")
                strValue1 = FrontObject.GetMultiSelectionHelp("SmplTnA.ActivityID", arrParamString(107))

                strSql &= " And SR.pRowID in (Select SmplTnA.SRID From SmplTnA " & _
                    "   Where SmplTnA.SRID = SR.pRowID " & strValue1 & "" & _
                    "       And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                    "   ) "
            Case 60, 61                         ' 60 - Date of Cancellation; 61 - Date of Recontinue 
                strValue = " RecStatusDt"
                strSql &= " And SR." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    "       And DateAdd(d, -1, SR." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & "" & _
                    "       And  " & IIf(Val(arrParamString(24)) = 60, "SR.Status='65'", "SR.Status='00' And ISNULL(gdRecontinueReasonSR.MainDescr,SR.SRCancelReasonDescr) <>'' ") & ""

            Case 12                             ' 12 - EDI Import Date
                strSql &= " And Exists (Select * From EDIImportFileDataSR0 d0 Where d0.SampleRequestID = SR.pRowID)"

                If Trim(arrParamString(2)) <> "" Then strSql &= " And SR.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, SR.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- SR Status -------------------------------------------
        Select Case Val(arrParamString(25))
            Case 0        ' Open
                strSql &= " And SR.Status = '00' "
            Case 2        ' Archieve
                strSql &= " And (SR.Status = '50' or SR.Status = '65') "
            Case 3        ' Approved
                strSql &= " And SR.Status = '20' "
            Case 4        ' Cancel
                strSql &= " And SR.Status = '50' "
            Case 7        ' All Samples, but not cancelled
                strSql &= " And SR.Status <> '65' "
            Case 41        ' TnA Not Generated
                strSql &= " AND CONVERT(INT,SR.Status) = 0 AND SR.pRowID Not IN (Select SmplTnA.SRID From SmplTnA WHERE SmplTnA.SRID = SR.pRowID) "
            Case 49        ' Pending to Allocate
                strSql &= " AND CONVERT(INT,SR.Status) = 0 AND SR.MRTeam IS NULL "
            Case 12, 13, 14, 15, 16        ' 12 - Price Okay, but No PO; 13 - but No PO; 14 - PO Received; 15 - Order Received Overdue; 16 - Active POs
                If Val(arrParamString(25)) = 12 Then strSql &= " AND ISNULL(SR.IsPriceOkay,0) > 0 "
                strValue1 = "0,20,70" & IIf(Val(arrParamString(25)) = 16, "", ",65")
                strSql &= " AND CONVERT(INT,SR.Status) < 65 AND SR.ItemID " & IIf(Val(arrParamString(25)) = 12 OrElse Val(arrParamString(25)) = 13, " NOT IN ", " IN ") & " " & _
                    "           (SELECT POItemDtl.ItemID FROM POItemDtl " & _
                    "               INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "               INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "               WHERE POItemDtl.ItemID = SR.ItemID AND POHdr.CustomerID = SR.CustomerID " & _
                    "                   AND CONVERT(int,POHdr.Status) IN (" & strValue1 & ") AND CONVERT(int, POItemHdr.Status) IN (" & strValue1 & ") " & _
                    "           ) "
                If Val(arrParamString(25)) = 15 Then strSql &= " AND SR.ExpOrderDt IS NOT NULL AND DATEDIFF(dd, SR.ExpOrderDt, getDate()) > 0  "

            Case 18         ' 18 - Season Changed
                strSql &= " And ISNULL(SR.POSeasonID,'') <> '' AND ISNULL(SR.POSeasonID,'') <> ISNULL(SR.SeasonID,'') "
            Case Else        'All
        End Select
        ' -- End - SR Status -------------------------------------

        ' Comments
        Select Case Val(arrParamString(26))
            Case 1        ' Have comments unread
                strSql &= " And (Select Count(*) from Comment c1 " & _
                    "               Where c1.ContextType = '61' And c1.ContextID = SR.pRowID " & _
                    "                       /* Comment Not Read by User */ " & _
                    "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                                Where cl1.CommentHdrID = c1.pRowID " & _
                    "                                       And cl1.recUser = '" & UserID & "') " & _
                    "                       /* Comment have No Attention or Me as Attention */ " & _
                    "                   And ( " & _
                    " 	                        ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
                    "                       OR " & _
                    " 	                        ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & UserID & "') ) " & _
                    "                       ) " & _
                    "           ) > 0 "
            Case 2        ' Have comments
                strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                    " Where c1.ContextType = '61' And c1.ContextID = SR.pRowID) > 0 "
            Case Else        'All
                ' - DO Nothing
        End Select

        ' Sample MileStone
        If Trim(arrParamString(27)) <> "" Then
            strSql &= " AND SR.pRowID IN (SELECT SmplTnA.SRID FROM SmplTnA " & _
             "      Where SmplTnA.ActivityID = '" & Trim(arrParamString(27)) & "'   " & _
             "          AND SmplTnA.ActualDt IS NOT NULL) "
        End If

        ' Sample Type
        If Trim(arrParamString(29)) <> "" Then strSql &= " And SR.SampleTypeID = '" & Trim(arrParamString(29)) & "'"

        '  Include History
        If Val(arrParamString(62)) <> 1 Then
            strSql &= " And SR.pRowID in (Select Top 1 s1.pRowID From SampleRqstHdr s1 " & _
            "               Where s1.CustomerID = SR.CustomerID And s1.VendorID = SR.VendorID " & _
            "               And s1.ItemID = SR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SR.ColorID,'') " & _
            "               Order by s1.Status Asc, s1.pRowID Desc ) "

        End If
        '----------------------------------------------------------

        ' -- Search ----------------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strValue = Trim(arrParamString(47))
            strSql &= " And (SR.ItemDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or ItemMst.ItemNo Like '%" & FrontObject.PadZeros(strValue, 2) & "%' " & _
                " Or ItemMst.ItemNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or ItemMst.IntroCode2 Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or ItemMst.ItemBriefDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or GenColor.MainDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or GenSizeGroup.MainDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or GenSizeGroupMst.SizeGroupDescr Like '%" & Replace(strValue, "'", "''") & "%'  " & _
                " Or SR.CustRefNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or SR.CustRefNo2 Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or SR.VenRefNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or SR.ItemDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or Cust.DisplayName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or Ven.DisplayName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or mrST.UserName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or umDesigner.UserName Like '%" & Replace(strValue, "'", "''") & "%') "
        End If
        ' -- End - Search ----------------------------------------


        ' -- Specific Search -------------------------------------
        If Trim(arrParamString(48)) <> "" Then
            strValue = Trim(arrParamString(48))
            strSql &= " And (SR.CustRefNo2 Like '%" & Replace(strValue, "'", "''") & "%') "
        End If
        If Trim(arrParamString(49)) <> "" Then
            strValue = Trim(arrParamString(49))
            strSql &= " And (ItemMst.ItemBriefDescr Like '%" & Replace(strValue, "'", "''") & "%') "
        End If
        If Trim(arrParamString(50)) <> "" Then
            strValue = Trim(arrParamString(50))
            strSql &= " And (SR.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or SR.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                " Or ItemMst.ItemNo Like '%" & FrontObject.PadZeros(strValue, 2) & "%' " & _
                " Or ItemMst.ItemNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or SR.CustRefNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or SR.CustRefNo2 Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or ItemMst.ItemBriefDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or SR.VenRefNo Like '%" & Replace(strValue, "'", "''") & "%' )"
        End If
        ' --------------------------------------------------------

        ' -- Day Slab --------------------------------------------
        If Trim(arrParamString(58)) <> "" Then strSql &= SRListing16_DaySlabFilter()
        ' -- End - Daye Slab -------------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Item ID
        If Trim(arrParamString(80)) <> "" Then strSql &= " And SR.ItemID = '" & Trim(arrParamString(80)) & "' "

        ' Customer; Buyer; Department; Customer Country
        strSql &= FrontObject.GetMultiSelectionHelp("SR.CustomerID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.CustBuyerID", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.CustDeptID", Trim(arrParamString(84)))
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "SR.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = SR.CustomerID And aAddr.AddrType = '01 ##WHERE## )")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSql &= FrontObject.GetMultiSelectionHelp("SR.VendorID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.VenMerchID", Trim(arrParamString(86)))
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "SR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = SR.VendorID And aAddr.AddrType = '01' ##WHERE## )")
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "SR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = SR.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        strSql &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "ItemMst.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
                                        " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                                        " Where gdProd.pGenRowID = ItemMst.ProdID ##WHERE##)")

        ' Product Sub - Category
        strSql &= FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", arrParamString(90), "ItemMst.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
                                " Where gdProd.pGenRowID = ItemMst.ProdID ##WHERE##)")

        ' Product
        strSql &= FrontObject.GetMultiSelectionHelp("ItemMst.ProdID", Trim(arrParamString(91)))

        ' Team; MR; QR; LR; QPA
        strSql &= FrontObject.GetMultiSelectionHelp("SR.TeamID", Trim(arrParamString(92)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.MRTeam", Trim(arrParamString(93)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.QRID", Trim(arrParamString(94)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.LRID", Trim(arrParamString(95)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.QPAID", Trim(arrParamString(96)))

        ' Season; Currency; Price Term
        strSql &= FrontObject.GetMultiSelectionHelp("SR.SeasonID", Trim(arrParamString(97)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.CurrencyID", Trim(arrParamString(98)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.PriceTermID", Trim(arrParamString(99)))

        ' Theme
        strSql &= FrontObject.GetMultiSelectionHelp("SR.ThemeID", Trim(arrParamString(100)))

        ' PO Season
        strSql &= FrontObject.GetMultiSelectionHelp("SR.POSeasonID", Trim(arrParamString(101)))

        ' Season + Part
        strSql &= FrontObject.GetMultiSelectionHelp("ISNULL(SR.SeasonID,ItemMst.SeasonID) + ')SI(' + ISNULL(ItemMst.IntroCode2,'')", Trim(arrParamString(102)))

        ' Brand
        strSql &= FrontObject.GetMultiSelectionHelp("ItemMst.BrandID", Trim(arrParamString(103)))

        ' Classification
        strSql &= FrontObject.GetMultiSelectionHelp("ItemMst.ClassificationID", Trim(arrParamString(104)))

        ' Base Material Category      
        strSql &= FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(105)), "ItemMst.pRowID in (Select im.ItemID From vwItemMstMaterials im " & _
            " INNER JOIN MaterialMst mm on mm.pRowID = im.MaterialID " & _
            " WHERE im.ItemID = ItemMst.pRowID  ##WHERE## )")

        ' Base Material    
        strSql &= FrontObject.GetMultiSelectionHelp("im.MaterialID", Trim(arrParamString(106)), "ItemMst.pRowID in (Select im.ItemID From vwItemMstMaterials im " & _
            " Where im.ItemID = ItemMst.pRowID  ##WHERE## )")

        ' Activity
        strSql &= FrontObject.GetMultiSelectionHelp("SmplTnA.ActivityID", Trim(arrParamString(107)), "SR.pRowID in (Select SmplTnA.SRID " & _
            " FROM SmplTnA WHERE SmplTnA.SRID = SR.pRowID ##WHERE## )")

        ' Responsibility
        strSql &= FrontObject.GetMultiSelectionHelp("SmplTnA.SubTeamID", Trim(arrParamString(108)), "SR.pRowID in (Select SmplTnA.SRID " & _
            " FROM SmplTnA WHERE SmplTnA.SRID = SR.pRowID ##WHERE## )")
        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        ' Order By
        strSql &= " Order By SR.pRowID "

        ds = CommonFxn.GetData(strSql)
        dtRep = ds.Tables(0)
        ' ==============================================================================================
        If dtUserColumnName.Select("(FieldName='Sample_Colors' " & _
            " Or FieldName='Sample_Components' " & _
            " Or FieldName='Sample_Price_Quotes' " & _
            " Or Substring(FieldName,1,5)='TSPC_' " & _
            " Or Substring(FieldName,1,4)='TGT_' " & _
            " Or Substring(FieldName,1,4)='ACT_' " & _
            " Or Substring(FieldName,1,9)='StartTGT_' " & _
            " Or Substring(FieldName,1,9)='StartACT_' " & _
            " Or Substring(FieldName,1,4)='DAY_' " & _
            " Or Substring(FieldName,1,5)='DAYS_' " & _
            " Or Substring(FieldName,1,4)='STT_' " & _
            " Or Substring(FieldName,1,4)='TRC_' " & _
            " Or Substring(FieldName,1,4)='TRL_' " & _
            " Or Substring(FieldName,1,4)='AFC_' " & _
            " Or Substring(FieldName,1,4)='AFL_' " & _
            " Or Substring(FieldName,1,10)='TnA_Color_' " & _
            " Or Substring(FieldName,1,13)='TnA_Component_' " & _
            " Or Substring(FieldName,1,8)='Remarks_')").Length < 1 Then
            SRListing016 = dtRep
            Exit Function
        End If

        ' == Populate Data for Sample T n A into Activity Columns ======================================
        For intRowLoop = 0 To dtRep.Rows.Count - 1

            ' Populate Sample Colors
            If dtUserColumnName.Select("FieldName='Sample_Colors'").Length > 0 Then
                SRListing16_Populate_Sample_Colors(dtRep.Rows(intRowLoop))
            End If

            ' Populate Sample Components
            If dtUserColumnName.Select("FieldName='Sample_Components'").Length > 0 Then
                SRListing16_Populate_Sample_Components(dtRep.Rows(intRowLoop))
            End If

            ' Populate Sample Price Quotes
            If dtUserColumnName.Select("FieldName='Sample_Price_Quotes'").Length > 0 Then
                SRListing16_Populate_Sample_Price_Quotes(dtRep.Rows(intRowLoop))
            End If

            ' Populate Technical Specification
            If dtUserColumnName.Select("Substring(FieldName,1,5)='TSPC_'").Length > 0 Then
                SRListing16_Populate_Sample_Technical_Specification(dtRep.Rows(intRowLoop))
            End If

            ' Populate Sample TnA
            If dtUserColumnName.Select("(Substring(FieldName,1,5)='TSPC_' " & _
                " Or Substring(FieldName,1,4)='TGT_' " & _
                " Or Substring(FieldName,1,4)='ACT_' " & _
                " Or Substring(FieldName,1,9)='StartTGT_' " & _
                " Or Substring(FieldName,1,9)='StartACT_' " & _
                " Or Substring(FieldName,1,4)='DAY_' " & _
                " Or Substring(FieldName,1,5)='DAYS_' " & _
                " Or Substring(FieldName,1,4)='STT_' " & _
                " Or Substring(FieldName,1,4)='TRC_' " & _
                " Or Substring(FieldName,1,4)='TRL_' " & _
                " Or Substring(FieldName,1,4)='AFC_' " & _
                " Or Substring(FieldName,1,4)='AFL_' " & _
                " Or Substring(FieldName,1,10)='TnA_Color_' " & _
                " Or Substring(FieldName,1,13)='TnA_Component_' " & _
                " Or Substring(FieldName,1,8)='Remarks_')").Length > 0 Then
                SRListing16_Populate_Sample_TnA(dtRep.Rows(intRowLoop), strSelectedActivityList)
            End If
        Next
        ' ==============================================================================================

        SRListing016 = dtRep
    End Function
    Private Sub SRListing16_Populate_Sample_TnA(ByRef drSR16 As DataRow, ByVal sSelectedActivityList As String)

        Dim iLoop, iPendingCount, iStartPendingCount, intDays, iTargetRevisionCount, iActivityFailedCount, iActivityType As Integer
        Dim sQry, strActivityID, strColorString, strComponentString, strColorConfig, strRemarkString, sTargetRevisionLog, sActivityFailedLog As String
        Dim dtTargetDate, dtStartTargetDate, dtActualDate, dtStartActualDate As Date
        Dim ds0 As DataSet

        ' --- Load Technical Specification -----------------------------------
        sQry = " Select SmplTnA.pRowID As SmplTnARowID, SmplTnA.ActivityID, gdAct.numVal3 as ActivityType, ISNULL(gdAct.chrVal2,'') As ColorConfig, " & _
            "       SmplTnA.EstimatedDt, SmplTnA.StartEstimatedDt, SmplTnA.ActualDt, SmplTnA.StartActualDt, IsNull(SmplTnA.SubTeamID, '') As SubTeamID, " & _
            "       ISNULL(gdColor.MainDescr,'') As ColorDescr, ISNULL(SRComp.CompDescr,'') As ComponentDescr, SmplTnA.JointResponsibilityID As JointID, "

        If dtUserColumnName.Select("Substring(FieldName,1,4)='TRC_'").Length > 0 Then
            sQry &= " TargetRevisionCount = ISNULL((SELECT COUNT(*) FROM SmplTnATargetRevision SmplTnAHistory Where SmplTnAHistory.SmplTnAID = SmplTnA.pRowID AND SmplTnAHistory.recStatus = 0),0), "
        Else : sQry &= " 0 As TargetRevisionCount, "
        End If

        If dtUserColumnName.Select("Substring(FieldName,1,4)='TRL_'").Length > 0 Then
            sQry &= " [dbo].[SmplTnARevisionLog] (SmplTnA.pRowID,0) As TargetRevisionLog, "
        Else : sQry &= " 0 As TargetRevisionLog, "
        End If

        If dtUserColumnName.Select("Substring(FieldName,1,4)='AFC_'").Length > 0 Then
            sQry &= " ActivityFailedCount = ISNULL((SELECT COUNT(*) FROM SmplTnATargetRevision SmplTnAHistory Where SmplTnAHistory.SmplTnAID = SmplTnA.pRowID AND SmplTnAHistory.recStatus = 1),0), "
        Else : sQry &= " 0 As ActivityFailedCount, "
        End If

        If dtUserColumnName.Select("Substring(FieldName,1,4)='AFL_'").Length > 0 Then
            sQry &= " [dbo].[SmplTnARevisionLog] (SmplTnA.pRowID,1) As ActivityFailedLog, "
        Else : sQry &= " 0 As ActivityFailedLog, "
        End If

        sQry &= "       ISNULL(SmplTnA.Remarks,'') As Remarks " & _
            " From SmplTnA " & _
            " Inner Join GenMst gdAct on gdAct.GenID = '047' And gdAct.recEnable = 1 And gdAct.pGenRowID = SmplTnA.ActivityID " & _
            " Left Join SampleRqstColor SC on SC.pRowID  = SmplTnA.SRColorRowID " & _
            " Left Join GenMst gdColor on gdColor.GenID = '010' And gdColor.pGenRowID = SC.ColorID " & _
            " Left Join SampleComponent SRComp on SRComp.pRowID = SmplTnA.SRComponentRowID " & _
            " Where SmplTnA.SRID = '" & drSR16.Item("SR_No") & "' "
        If Trim(sSelectedActivityList) <> "" Then
            sQry &= " And SmplTnA.ActivityID in (" & Trim(sSelectedActivityList) & ")"
        Else : sQry &= " And gdAct.numVal2 = 1 "
        End If
        '' sQry &= " Group by SmplTnA.ActivityID, SmplTNa.Remarks "
        sQry &= " Order by ActivityID, ColorDescr "
        ds0 = CommonFxn.GetData(sQry)
        ' --------------------------------------------------------------------

        ' --- Populate Technical Specification -------------------------------
        iLoop = 0
        While iLoop < ds0.Tables(0).Rows.Count
            strActivityID = Trim(ds0.Tables(0).Rows(iLoop).Item("ActivityID"))
            iActivityType = Trim(ds0.Tables(0).Rows(iLoop).Item("ActivityType"))
            strColorConfig = ds0.Tables(0).Rows(iLoop).Item("ColorConfig")
            If Trim(strColorConfig) = "" Then strColorConfig = strDelayDaysCriteria

            dtTargetDate = DateTime.Now.AddYears(20) : dtStartTargetDate = DateTime.Now.AddYears(20)
            dtActualDate = DateTime.Now.AddYears(-20) : dtStartActualDate = DateTime.Now.AddYears(-20)
            iPendingCount = 0 : iStartPendingCount = 0 : strColorString = "" : strComponentString = "" : strRemarkString = ""
            iTargetRevisionCount = 0 : sTargetRevisionLog = "" : iActivityFailedCount = 0 : sActivityFailedLog = ""

            Do While iLoop < ds0.Tables(0).Rows.Count
                If Trim(ds0.Tables(0).Rows(iLoop).Item("ActivityID")) <> strActivityID Then Exit Do

                iTargetRevisionCount += Val(ds0.Tables(0).Rows(iLoop).Item("TargetRevisionCount"))
                sQry = Replace(Trim(ds0.Tables(0).Rows(iLoop).Item("TargetRevisionLog")), ")SEP(", "<br />")
                If InStr(sTargetRevisionLog, sQry) < 1 Then sTargetRevisionLog &= IIf(Trim(sTargetRevisionLog) = "", "", "<br />") & sQry

                iActivityFailedCount += Val(ds0.Tables(0).Rows(iLoop).Item("ActivityFailedCount"))
                sQry = Replace(Trim(ds0.Tables(0).Rows(iLoop).Item("ActivityFailedLog")), ")SEP(", "<br />")
                If InStr(sActivityFailedLog, sQry) < 1 Then sActivityFailedLog &= IIf(Trim(sActivityFailedLog) = "", "", "<br />") & sQry

                If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("EstimatedDt")) Then
                    If CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("EstimatedDt"), dtTargetDate) > 0 Then
                        dtTargetDate = ds0.Tables(0).Rows(iLoop).Item("EstimatedDt")
                    End If
                End If

                If InStr("__2__3__", "_" & Format(iActivityType, "0") & "_") > 0 Then
                    If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("StartEstimatedDt")) Then
                        If CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("StartEstimatedDt"), dtStartTargetDate) > 0 Then
                            dtStartTargetDate = ds0.Tables(0).Rows(iLoop).Item("StartEstimatedDt")
                        End If
                    End If

                    If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("StartActualDt")) Then
                        If CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("StartActualDt"), dtStartActualDate) < 0 Then
                            dtStartActualDate = ds0.Tables(0).Rows(iLoop).Item("StartActualDt")
                        End If
                    Else : iStartPendingCount += 1
                    End If
                End If

                If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("ActualDt")) Then
                    If CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("ActualDt"), dtActualDate) < 0 Then
                        dtActualDate = ds0.Tables(0).Rows(iLoop).Item("ActualDt")
                    End If
                Else : iPendingCount += 1
                End If

                If InStr(strColorString, "|" & Trim(ds0.Tables(0).Rows(iLoop).Item("ColorDescr")) & "|") < 1 And Trim(ds0.Tables(0).Rows(iLoop).Item("ColorDescr")) <> "" Then
                    strColorString &= "|" & Trim(ds0.Tables(0).Rows(iLoop).Item("ColorDescr")) & "|"
                End If
                If InStr(strComponentString, "|" & Trim(ds0.Tables(0).Rows(iLoop).Item("ComponentDescr")) & "|") < 1 And Trim(ds0.Tables(0).Rows(iLoop).Item("ComponentDescr")) <> "" Then
                    strComponentString &= "|" & Trim(ds0.Tables(0).Rows(iLoop).Item("ComponentDescr")) & "|"
                End If
                If InStr(strRemarkString, "|" & Trim(ds0.Tables(0).Rows(iLoop).Item("Remarks")) & "|") < 1 And Trim(ds0.Tables(0).Rows(iLoop).Item("Remarks")) <> "" Then
                    strRemarkString &= "|" & Trim(ds0.Tables(0).Rows(iLoop).Item("Remarks")) & "|"
                End If
                iLoop += 1
            Loop

            Try
                If dtTargetDate.Year - DateTime.Now.Year < 10 Then
                    drSR16.Item("TGT_" & strActivityID) = dtTargetDate
                End If

                If InStr("__2__3__", "_" & Format(iActivityType, "0") & "_") > 0 Then
                    If dtStartTargetDate.Year - DateTime.Now.Year < 10 Then
                        drSR16.Item("StartTGT_" & strActivityID) = dtStartTargetDate
                    End If
                    If iStartPendingCount < 1 And DateTime.Now.Year - 10 < dtStartActualDate.Year Then
                        drSR16.Item("StartAct_" & strActivityID) = dtStartActualDate

                        intDays = 0 : If dtStartTargetDate.Year - DateTime.Now.Year < 10 Then intDays = CommonFxn.DateCheck.GetDatesDifference(dtStartTargetDate, dtStartActualDate)
                        If intDays > 0 Then
                            'drSR16.Item("DAYS_" & strActivityID) = intDays
                            'drSR16.Item("_h_StartACT_COLOR_STAT_" & strActivityID) = FrontObject.DelayDaysToColorConfig(intDays, strColorConfig)
                        End If
                    Else                                                                                ' Pending
                        intDays = 0 : If dtStartTargetDate.Year - DateTime.Now.Year < 10 Then intDays = CommonFxn.DateCheck.GetDatesDifference(dtStartTargetDate, DateTime.Now)
                        If intDays > 0 Then
                            drSR16.Item("DAYS_" & strActivityID) = intDays
                            drSR16.Item("_h_StartTGT_COLOR_STAT_" & strActivityID) = FrontObject.DelayDaysToColorConfig(intDays, strColorConfig)
                        End If
                    End If
                End If

                If iPendingCount < 1 And DateTime.Now.Year - 10 < dtActualDate.Year Then       ' Completed
                    drSR16.Item("ACT_" & strActivityID) = dtActualDate

                    intDays = CommonFxn.DateCheck.GetDatesDifference(dtTargetDate, dtActualDate)
                    If intDays > 0 Then
                        drSR16.Item("STT_" & strActivityID) = "Completed but Delayed"
                        'drSR16.Item("DAY_" & strActivityID) = intDays
                        'drSR16.Item("_h_ACT_COLOR_STAT_" & strActivityID) = FrontObject.DelayDaysToColorConfig(intDays, strColorConfig)
                    Else
                        drSR16.Item("STT_" & strActivityID) = "Completed"
                    End If

                Else                                                                                ' Pending
                    intDays = CommonFxn.DateCheck.GetDatesDifference(dtTargetDate, DateTime.Now)
                    If intDays > 0 Then
                        drSR16.Item("STT_" & strActivityID) = "Delayed"
                        If InStr("__2__3__", "_" & Format(iActivityType, "0") & "_") < 1 Or (iStartPendingCount < 1 And DateTime.Now.Year - 10 < dtStartActualDate.Year) Then
                            drSR16.Item("DAY_" & strActivityID) = intDays
                            drSR16.Item("_h_TGT_COLOR_STAT_" & strActivityID) = FrontObject.DelayDaysToColorConfig(intDays, strColorConfig)
                        End If
                    Else
                        drSR16.Item("STT_" & strActivityID) = "In Progress"
                    End If
                End If

                drSR16.Item("TRC_" & strActivityID) = iTargetRevisionCount
                drSR16.Item("TRL_" & strActivityID) = sTargetRevisionLog
                drSR16.Item("AFC_" & strActivityID) = iActivityFailedCount
                drSR16.Item("AFL_" & strActivityID) = sActivityFailedLog

                drSR16.Item("TnA_Color_" & strActivityID) = Replace(Replace(strColorString, "||", ", "), "|", "")
                drSR16.Item("TnA_Component_" & strActivityID) = Replace(Replace(strComponentString, "||", ", "), "|", "")
                drSR16.Item("Remarks_" & strActivityID) = Replace(Replace(strRemarkString, "||", ", "), "|", "")
                drSR16.Item("_h_SmplTnA_RowID" & strActivityID) = ds0.Tables(0).Rows(iLoop).Item("SmplTnARowID")
                drSR16.Item("JointID") = ds0.Tables(0).Rows(iLoop).Item("JointID")
                drSR16.Item("SubTeamID") = ds0.Tables(0).Rows(iLoop).Item("SubTeamID")

            Catch ex As Exception
            End Try

        End While
        ' --------------------------------------------------------------------
    End Sub
    Private Sub SRListing16_Populate_Sample_Technical_Specification(ByRef drSR16 As DataRow)
        Dim iLoop As Integer
        Dim sQry, sValue As String
        Dim ds0 As DataSet

        ' --- Load Technical Specification -----------------------------------
        sQry = "Select SRT.TemplateTypeID, IsNulL(SRT.ExtractDescr,'') As ExtractDescr " & _
            " From SampleRqstTechSpecs SRT " & _
            " Inner Join SysData22 Sys on Sys.GenID = '12' And Sys.MainID = SRT.TemplateTypeID " & _
            " Where SRT.SRID = '" & Trim(drSR16.Item("SR_No")) & "' " & _
            " Order by IsDefault, pRowID desc "
        ds0 = CommonFxn.GetData(sQry)
        ' --------------------------------------------------------------------

        ' --- Populate Technical Specification -------------------------------
        For iLoop = 0 To ds0.Tables(0).Rows.Count - 1
            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("TemplateTypeID"))
            drSR16.Item("TSPC_" & sValue) = ds0.Tables(0).Rows(iLoop).Item("ExtractDescr")
        Next
        ' --------------------------------------------------------------------
    End Sub
    Private Sub SRListing16_Populate_Sample_Colors(ByRef drSR16 As DataRow)
        Dim iLoop As Integer
        Dim sQry, sString, sValue As String
        Dim ds0 As DataSet

        ' --- Load Color Matix -----------------------------------------------
        sQry = " Select SC.pRowID, SC.ColorID, GenMst.MainDescr As ColorDescr " & _
            " From SampleRqstColor SC " & _
            " Inner Join GenMst ON GenMst.pGenRowID = SC.ColorID " & _
            " Where SRID = '" & Trim(drSR16.Item("SR_No")) & "' " & _
            " Order by pRowID "
        ds0 = CommonFxn.GetData(sQry)
        ' --------------------------------------------------------------------

        ' --- Populate Color Matix -------------------------------------------
        sString = ""
        For iLoop = 0 To ds0.Tables(0).Rows.Count - 1
            sValue = "|" & Trim(ds0.Tables(0).Rows(iLoop).Item("ColorDescr")) & "|"
            If InStr(sString, sValue) < 1 Then sString &= sValue
        Next
        drSR16.Item("Sample_Colors") = Replace(Replace(sString, "||", ", "), "|", "")
        ' --------------------------------------------------------------------
    End Sub
    Private Sub SRListing16_Populate_Sample_Components(ByRef drSR16 As DataRow)
        Dim iLoop As Integer
        Dim sQry, sString, sValue As String
        Dim ds0 As DataSet

        ' --- Load Component Matix -----------------------------------------------
        sQry = " Select SC.pRowID, SC.CompDescr As ComponentDescr, SC.SourceDescr,Isnull(gn.MainDescr,'') As MainDescr  " & _
            " From SampleComponent SC " & _
            " left join Genmst gn on gn.pGenRowID=SC.SourceDescrID " & _
            " Where SRID = '" & Trim(drSR16.Item("SR_No")) & "' " & _
            " Order by pRowID "
        ds0 = CommonFxn.GetData(sQry)
        ' --------------------------------------------------------------------

        ' --- Populate Component Matix -------------------------------------------
        sString = ""
        For iLoop = 0 To ds0.Tables(0).Rows.Count - 1
            If Trim(ds0.Tables(0).Rows(iLoop).Item("SourceDescr")) = "" Then
                sValue = "|" & Trim(ds0.Tables(0).Rows(iLoop).Item("ComponentDescr")) _
                & IIf(Trim(ds0.Tables(0).Rows(iLoop).Item("MainDescr")) = "", "", " (" & Trim(ds0.Tables(0).Rows(iLoop).Item("MainDescr")) & ")") & "|"
            Else
                sValue = "|" & Trim(ds0.Tables(0).Rows(iLoop).Item("ComponentDescr")) _
                & IIf(Trim(ds0.Tables(0).Rows(iLoop).Item("SourceDescr")) = "", "", " (" & Trim(ds0.Tables(0).Rows(iLoop).Item("SourceDescr")) & ")") & "|"
            End If
            If InStr(sString, sValue) < 1 Then sString &= sValue
        Next
        drSR16.Item("Sample_Components") = Replace(Replace(sString, "||", ", "), "|", "")
        ' --------------------------------------------------------------------
    End Sub
    Private Sub SRListing16_Populate_Sample_Price_Quotes(ByRef drSR16 As DataRow)
        Dim iLoop As Integer
        Dim sQry, sString As String
        Dim ds0 As DataSet

        ' --- Load Price Quotes ----------------------------------------------
        sQry = "Select pRowID, QtyVolDescr, QtyVolume, TargetCost, QuotedPrice, ISNULL(Remarks,'') As Remarks " & _
            " From SampleRqstRate " & _
            " Where SRID = '" & Trim(drSR16.Item("SR_No")) & "' " & _
            " Order by QtyVolDescr, QtyVolume "
        ds0 = CommonFxn.GetData(sQry)
        If ds0.Tables(0).Rows.Count < 1 Then Exit Sub
        ' --------------------------------------------------------------------

        ' --- Populate Price Quotes ------------------------------------------
        sString = ""
        If InStr("__06__08__", "_" & Format(intReportMode, "00") & "_") < 1 Then
            sString &= "<table border='0' cellpadding='1' cellspacing='0' width='100%' >"
            sString &= "<tr>"
            sString &= "<td nowrap align='center' width='1%' class='questext2 Bold BorderRight BorderBottom'>Slab</td>"
            sString &= "<td nowrap align='right' width='1%' class='questext2 Bold BorderRight BorderBottom'>Target</td>"
            sString &= "<td nowrap align='right' width='1%' class='questext2 Bold BorderRight BorderBottom'>Quote</td>"
            sString &= "<td nowrap align='left' width='1%' class='questext2 Bold BorderBottom'>Remarks</td>"
            sString &= "</tr>"
        Else
            sString &= "<Root>"
            sString &= "<Table>"
            sString &= "<Col1>Slab"
            sString &= ")S(C)S(9</Col1>"
            sString &= "<Col2>Target"
            sString &= ")S(C)S(9</Col2>"
            sString &= "<Col3>Quote"
            sString &= ")S(C)S(9</Col3>"
            sString &= "<Col4>Remarks"
            sString &= ")S(C)S(9</Col4>"
            sString &= "</Table>"
        End If

        For iLoop = 0 To ds0.Tables(0).Rows.Count - 1
            If InStr("__06__08__", "_" & Format(intReportMode, "00") & "_") < 1 Then
                sString &= "<tr>"

                sString &= "<td nowrap align='center' width='1%' class='questext2 BorderRight BorderBottom'>"
                sString &= "" & IIf(iLoop = ds0.Tables(0).Rows.Count - 1, ">", "<=") & " " & Format(ds0.Tables(0).Rows(iLoop).Item("QtyVolume"), "##0") & "&nbsp;</td>"

                sString &= "<td nowrap align='right' width='1%' class='questext2 BorderRight BorderBottom'>"
                If ds0.Tables(0).Rows(iLoop).Item("TargetCost") > 0 Then sString &= "" & Trim(drSR16.Item("Currency")) & " " & Format(ds0.Tables(0).Rows(iLoop).Item("TargetCost"), "##0.###")
                sString &= "&nbsp;</td>"

                sString &= "<td nowrap align='right' width='1%' class='questext2 BorderRight BorderBottom'>"
                If ds0.Tables(0).Rows(iLoop).Item("QuotedPrice") > 0 Then sString &= "" & Trim(drSR16.Item("Currency")) & " " & Format(ds0.Tables(0).Rows(iLoop).Item("QuotedPrice"), "##0.###")
                sString &= "&nbsp;</td>"

                sString &= "<td nowrap align='left' width='1%' class='questext2 BorderBottom'>"
                sString &= "" & Trim(ds0.Tables(0).Rows(iLoop).Item("Remarks")) & "&nbsp;</td>"

                sString &= "</tr>"
                'ElseIf ds0.Tables(0).Rows(iLoop).Item("QuotedPrice") > 0 Then
                'sQry = ""
                'If ds0.Tables(0).Rows(iLoop).Item("TargetCost") > 0 Then
                '    sQry &= "Tgt: " & Trim(drSR16.Item("Currency")) & " " & Format(ds0.Tables(0).Rows(iLoop).Item("TargetCost"), "##0.###")
                'End If
                'If Trim(ds0.Tables(0).Rows(iLoop).Item("Remarks")) <> "" Then
                '    sQry &= IIf(Trim(sQry) = "", "", "; ") & Trim(ds0.Tables(0).Rows(iLoop).Item("Remarks"))
                'End If
                'sString &= IIf(Trim(sString) = "", "", "; ") _
                '    & "" & IIf(iLoop = ds0.Tables(0).Rows.Count - 1, ">", "<=") & " " & Format(ds0.Tables(0).Rows(iLoop).Item("QtyVolume"), "##0") _
                '    & ": " & Trim(drSR16.Item("Currency")) & " " & Format(ds0.Tables(0).Rows(iLoop).Item("QuotedPrice"), "##0.###") _
                '    & IIf(Trim(sQry) = "", "", " (" & sQry & ")")
            Else
                sString &= "<Table>"
                sString &= "<Col1>"
                sString &= "" & IIf(iLoop = ds0.Tables(0).Rows.Count - 1, ")GT(", ")LT(=") & " " & Format(ds0.Tables(0).Rows(iLoop).Item("QtyVolume"), "##0")
                sString &= ")S(C)S(9</Col1>"

                sString &= "<Col2>"
                If ds0.Tables(0).Rows(iLoop).Item("TargetCost") > 0 Then sString &= "" & Trim(drSR16.Item("Currency")) & " " & Format(ds0.Tables(0).Rows(iLoop).Item("TargetCost"), "##0.###")
                sString &= ")S(C)S(9</Col2>"

                sString &= "<Col3>"
                If ds0.Tables(0).Rows(iLoop).Item("QuotedPrice") > 0 Then sString &= "" & Trim(drSR16.Item("Currency")) & " " & Format(ds0.Tables(0).Rows(iLoop).Item("QuotedPrice"), "##0.###")
                sString &= ")S(C)S(9</Col3>"

                sString &= "<Col4>"
                sString &= "" & Trim(ds0.Tables(0).Rows(iLoop).Item("Remarks"))
                sString &= ")S(C)S(9</Col4>"

                sString &= "</Table>"

            End If
        Next

        If InStr("__06__08__", "_" & Format(intReportMode, "00") & "_") < 1 Then sString &= "</table>" Else sString &= "</Root>"

        ' --------------------------------------------------------------------
        drSR16.Item("Sample_Price_Quotes") = sString
    End Sub
    Private Sub SRListing16_Populate_Sample_Price_QuotesV1(ByRef drSR16 As DataRow)
        Dim iLoop As Integer
        Dim sQry, sString, sValue As String
        Dim ds0 As DataSet

        ' --- Load Price Quotes ----------------------------------------------
        sQry = "Select pRowID, QtyVolDescr, QtyVolume, TargetCost, QuotedPrice, ISNULL(Remarks,'') As Remarks " & _
            " From SampleRqstRate " & _
            " Where SRID = '" & Trim(drSR16.Item("SR_No")) & "' " & _
            " Order by QtyVolDescr, QtyVolume "
        ds0 = CommonFxn.GetData(sQry)
        ' --------------------------------------------------------------------

        ' --- Populate Price Quotes ------------------------------------------
        sString = ""
        For iLoop = 0 To ds0.Tables(0).Rows.Count - 1
            sValue = Trim(drSR16.Item("Currency")) & " " & Format(ds0.Tables(0).Rows(iLoop).Item("QuotedPrice"), "##0.###") _
                & " for " & IIf(iLoop = ds0.Tables(0).Rows.Count - 1, ">", "<=") _
                & " " & Format(ds0.Tables(0).Rows(iLoop).Item("QtyVolume"), "##0") & ""
            If ds0.Tables(0).Rows(iLoop).Item("QuotedPrice") <= 0 Then Continue For
            sValue = "|" & Trim(sValue) & "|"
            If InStr(sString, sValue) < 1 Then sString &= sValue
        Next
        drSR16.Item("Sample_Price_Quotes") = Replace(Replace(sString, "||", "; "), "|", "")
        ' --------------------------------------------------------------------
    End Sub
    Public Function SRListing16_GetSR_MISFilter(ByVal sFilter As String) As String
        If Trim(sFilter) = "" Then Return ""
        Dim sQry, strWhere, arrFilter() As String

        arrFilter = Split(sFilter, ")BE(")
        If arrFilter.Length < 3 Then ReDim Preserve arrFilter(9)

        sQry = ""
        ' -- Vendor Duplicate Count ------------------------------
        If Val(arrFilter(0)) > 0 Then
            sQry &= " AND SR.CustomerID + '|'+ SR.ItemID IN " & _
                "                    (SELECT SRV.CustomerID + '|'+ SRV.ItemID " & _
                "                    FROM SampleRqstHdr SRV " & _
                "                    WHERE SRV.CustomerID = SR.CustomerID AND SRV.ItemID = SR.ItemID " & _
                "                       AND SRV.VendorID <> SR.VendorID AND SRV.pRowID <> SR.pRowID " & _
                "                       AND Convert(int, SRV.Status) <> 65) "
        End If
        ' --------------------------------------------------------  

        ' -- Activity Pending Filter -----------------------------
        If Trim(arrFilter(1)) <> "" Then
            strWhere = " AND SmplTnA.ActualDt IS NULL "
            If Trim(arrFilter(1)) <> "" Then strWhere &= " AND SmplTnA.ActivityID  " & IIf(InStr(Trim(LCase(arrFilter(1))), "null") > 0, " is null ", " = '" & Trim(arrFilter(1)) & "' ")

            'If Val(arrFilter(2)) < 1 Then
            '    strWhere &= " AND SRV.CustomerID +'|' + SRV.ItemID +'|' + SmplTnA.ActivityID " & _
            '                    "            NOT IN (SELECT OthSR.CustomerID +'|' + OthSR.ItemID +'|' + OthTnA.ActivityID " & _
            '                    "                       FROM SmplTnA OthTnA " & _
            '                    "                       INNER JOIN SampleRqstHdr OthSR on OthSR.pRowID = OthTnA.SRID " & _
            '                    "                       WHERE OthTnA.ActualDt IS NOT NULL " & _
            '                    "                           AND OthSR.CustomerID = SRV.CustomerID AND OthSR.ItemID = SRV.ItemID " & _
            '                    "                           AND OthTnA.ActivityID = SmplTnA.ActivityID " & _
            '                    "                    ) "
            'End If

            If Trim(arrFilter(3)) <> "" Then strWhere &= " AND SmplTnA.EstimatedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrFilter(3), 0) & " "
            If Trim(arrFilter(4)) <> "" Then strWhere &= " AND DATEADD(d, -1, SmplTnA.EstimatedDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrFilter(4), 0) & " "

            sQry &= " AND SR.pRowID IN (SELECT SmplTnA.SRID FROM SmplTnA " & _
                "   INNER JOIN SampleRqstHdr SRV ON SRV.pRowID = SmplTnA.SRID " & _
                "   WHERE SmplTnA.SRID = SR.pRowID " & strWhere & " )"
        End If
        ' --------------------------------------------------------  

        Return sQry
    End Function

    Private Function SRListing16_DaySlabFilter() As String
        Dim strRtnVal, strWhere, strJoin, strVal, arrDateFilterString() As String
        Dim iActivityStatus, iActivityCriteria As Integer

        If Trim(arrParamString(58)) = "" Then Return ""
        strRtnVal = "" : strWhere = "" : strJoin = "" : arrDateFilterString = Split(arrParamString(58), "^")
        If arrDateFilterString.Length < 5 Then ReDim Preserve arrDateFilterString(4)

        iActivityStatus = 0 : iActivityCriteria = 0
        If Trim(arrDateFilterString(0)) = "SA" Then                                     ' Sample Ageing
            iActivityStatus = Val(arrDateFilterString(1)) : iActivityCriteria = Val(arrDateFilterString(2))
            If iActivityStatus > 0 Then                  ' All~0|Done~1|Pending~2
                strVal = ""
                If iActivityStatus < 2 Then
                    If iActivityCriteria = 1 Then
                        strVal &= " (CASE WHEN gdAct.numVal3 = 2 THEN DATEDIFF(dd, SmplTnA.StartEstimatedDt, SmplTnA.StartActualDt) ELSE DATEDIFF(dd, SmplTnA.EstimatedDt, SmplTnA.ActualDt) END) "
                    Else
                        strVal &= " DATEDIFF(dd, SmplTnA.EstimatedDt, SmplTnA.ActualDt) "
                    End If
                Else
                    If iActivityCriteria = 1 Then
                        strVal &= " DateDiff(dd, (CASE WHEN gdAct.numVal3 = 2 THEN SmplTnA.StartEstimatedDt ELSE SmplTnA.EstimatedDt END), getDate()) "
                    Else
                        strVal &= "DateDiff(dd, SmplTnA.EstimatedDt, getDate())"
                    End If
                End If

                If Trim(arrDateFilterString(3)) = "" Then arrDateFilterString(3) = "-1"
                If Trim(arrDateFilterString(4)) = "" Then arrDateFilterString(4) = "-1"

                ' Deliveries
                If Val(arrDateFilterString(3)) = 0 AndAlso Val(arrDateFilterString(4)) = 0 Then
                    strWhere &= " AND " & strVal & " <= 0 "
                Else
                    If Val(arrDateFilterString(3)) >= 0 Then strWhere &= " AND " & strVal & " > " & Val(arrDateFilterString(3)) & " "
                    If Val(arrDateFilterString(4)) >= 0 Then strWhere &= " AND " & strVal & " <= " & Val(arrDateFilterString(4)) & " "
                End If
            End If
        Else                                                                            ' Sample Rejection Count
            iActivityStatus = Val(arrDateFilterString(0))
            strWhere &= " AND gdAct.numVal3 = 2"

            If Val(arrDateFilterString(3)) > 2 Then             ' 3~Pass Count
                iActivityStatus = 1
            ElseIf Val(arrDateFilterString(3)) > 0 Then         ' 1~Rejection Count, 2~Rejection + Submission Approval Count
                strJoin &= " INNER JOIN SmplTnATargetRevision TnARev on TnARev.SmplTnAID = SmplTnA.pRowID "
                strWhere &= " AND (TnARev.recStatus > 0 " & IIf(Val(arrDateFilterString(3)) > 1, " OR SmplTnA.StartActualDt IS NOT NULL ", "") & " ) "
            End If
        End If

        If iActivityStatus > 0 Then
            strWhere &= " AND SmplTnA.ActualDt IS " & IIf(iActivityStatus < 2, " NOT ", "") & " NULL "

            If iActivityStatus < 2 AndAlso iActivityCriteria = 1 Then
                strWhere &= " AND (CASE WHEN gdAct.numVal3 = 2 THEN (CASE WHEN SmplTnA.StartActualDt IS NOT NULL THEN 1 ELSE 0 END) ELSE 1 END) > 0 "
            ElseIf iActivityStatus > 1 AndAlso iActivityCriteria > 0 Then
                strWhere &= " AND (CASE WHEN gdAct.numVal3 = 2 THEN (CASE WHEN SmplTnA.StartActualDt IS " & IIf(iActivityCriteria > 1, "NOT", "") & " NULL THEN 1 ELSE 0 END) ELSE 1 END) > 0 "
            End If

        End If

        ' Activity & Responsibility
        strWhere &= FrontObject.GetMultiSelectionHelp("SmplTnA.ActivityID", Trim(arrParamString(107)))
        strWhere &= FrontObject.GetMultiSelectionHelp("SmplTnA.SubTeamID", Trim(arrParamString(108)))

        If Trim(strWhere) <> "" Then
            strRtnVal = "AND SR.pRowID in (SELECT SmplTnA.SRID FROM SmplTnA " & _
                                      " INNER JOIN GenMst gdAct on gdAct.pGenRowID = SmplTnA.ActivityID " & _
                                      "     " & strJoin & "         " & _
                                      "   WHERE SmplTnA.SRID = SR.pRowID " & _
                                      "           " & strWhere & " " & _
                                      "         ) "

        End If

        Return Trim(strRtnVal)
    End Function
#End Region

#Region " Exceptions Reporting "

#Region " 012047 - Generate - SR Exception Reporting "
    Public Function ExceptionReportingALLSR() As DataTable
        Dim strSql, strQry As String

        strReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Alerts & Exceptions"

        ' ============== Build SR Query ======================================================================
        ' --- Self (Exceptions) ----------------------
        strQry = BuildSRTnAExceptionsView(0, 0, "", True)                 ' Exception
        ' strQry &= BuildSRTnAExceptionsView(1, 3)              ' Intimation
        ' --------------------------------------------
        '' --- Get One SR Once ------------------------
        'strQry = " Select tbl1.ActivityTypeID, tbl1.ActivityTypeDescr, tbl1.ActivityID, MIN(tbl1.ExceptionType) As ExceptionType, tbl1._H_RowID " & _
        '    " From (" & strQry & ") tbl1 " & _
        '    " Group by tbl1.ActivityTypeID, tbl1.ActivityTypeDescr, tbl1.ActivityID, tbl1._H_RowID "
        '' --------------------------------------------
        ' ============== End - Build SR Query ================================================================

        ' == Base Query ================================================================================
        strSql = " Select gdActivity.MainDescr As Activity_, " & _
            " SmplTnA.EstimatedDt As Target_Date, SmplTnA.ActualDt As Completion_Date, " & _
            " Status = (Case When tbl.ExceptionType > 3 Then 'Recently done' Else (Case When DateDiff(day, SmplTnA.EstimatedDt, getdate()) >= 0 Then 'Overdue' Else 'Pending' End) End), " & _
            " SR.pRowID As SR_No, ISNULL(seas.MainDescr,'') As Season_, " & _
            " SR.RqstDT As Sample_Request_Date, SR.ReqdDt As Required_by, " & _
            " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Ven.DisplayName,'') as Vendor, " & _
            " ISNULL(team.TeamDescr,'') As Team_, ISNULL(mrST.UserName,'') as M_R, " & _
            " ItemMst.ItemNo As Item_Code, " & _
            " ISNULL(GenColor.MainDescr,'') As Color_, ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As Size_, " & _
            " ISNULL(SR.CustRefNo,'') As Customer_Item_Reference, ISNULL(SR.VenRefNo,'') As Vendor_Item_Reference, " & _
            " SR.ItemDescr As Item_Description, SR.SQty As Qty_to_Sample, " & _
            " ISNULL(GenProdCatg.MainDescr,'') As Product_Category, ISNULL(GenProdSubCatg.MainDescr,'') As Product_Sub_Category, ISNULL(GenProd.MainDescr,'') As Product_, " & _
            " SR.ICBM As Item_CBM, SR.IWt As Item_Weight, " & _
            " ISNULL(Dept.MainDescr,'') as Department, " & _
            " ISNULL(buyer.DisplayName,'') as Buyer, " & _
            " ISNULL(merch.DisplayName,'') as Vendor_Contact, " & _
            " ISNULL(teamCo.UserName,'') As Coordinator, ISNULL(qrST.UserName,'') as Q_R, " & _
            " ISNULL(lrST.UserName,'') as L_R, ISNULL(qpaST.UserName,'') as Q_P_A, " & _
            " Master_Pack_ = (Case LTRIM(RTRIM(SR.OPDescr)) When '' Then '' Else Substring(SR.OPDescr,3,100) " & _
            "               +' '+ (Case Substring(SR.OPDescr,1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " SR.OPCBM As Master_Pack_CBM, SR.OPQty As No_of_Items_per_Master_Pack, SR.OPWt As Master_Pack_Weight, " & _
            " SR.IPDescr As Inner_Pack_Specifications, SR.IPQty As No_of_Items_per_Inner_Pack, " & _
            " SR.IPCBM As Inner_Pack_CBM, SR.IPWt As Inner_Pack_Weight,  " & _
            " SR.VendorTargetDt As Vendor_Target, SR.TnAEndDt As Sampling_End_Date, " & _
            " SR.RecvdDt As Original_Request_Receipt, " & _
            " " & _
            " tbl._H_RowID " & _
            " From (" & strQry & ") tbl " & _
            " Inner Join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
            " Inner Join SmplTnA on SmplTnA.SRID = tbl._H_RowID And SmplTnA.ActivityID = tbl.ActivityID " & _
            " Inner Join SampleRqstHdr SR on SR.pRowID = SmplTnA.SRID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = SR.CustomerID " & _
            " Left Join AssoContact buyer On buyer.pRowID = SR.CustBuyerID " & _
            " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
            "            And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SR.CustDeptID " & _
            " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = SR.VendorID " & _
            " Left Join AssoContact merch On merch.pRowID = SR.VenMerchID " & _
            " Left Join TeamHdr team on team.pRowID = SR.TeamID " & _
            " Left Join UserMaster teamCo on teamCo.pUserID = team.CoUserID " & _
            " Left Join SubTeamHeader mrST on mrST.pRowID = SR.MRTeam " & _
            " Left Join SubTeamHeader qrST on qrST.pRowID = SR.QRID " & _
            " Left Join SubTeamHeader lrST on lrST.pRowID = SR.LRID " & _
            " Left Join SubTeamHeader qpaST on qpaST.pRowID = SR.QPAID " & _
            " Left Join ItemMst ItemMst On ItemMst.pRowID = SR.ItemID " & _
            " Left Join GenSizeGroupMst On GenSizeGroupMst.pRowID = SR.SizeID " & _
            " Left Join GenMst GenColor On GenColor.pGenRowID = SR.ColorID " & _
            " Left Join GenMst seas On seas.pGenRowID = SR.SeasonID " & _
            " Left join GenMst GenProd On GenProd.pGenRowID = ItemMst.ProdID  " & _
            " Left join GenMst GenProdSubCatg On GenProdSubCatg.pGenRowID = GenProd.chrVal3 " & _
            " Left join GenMst GenProdCatg On GenProdCatg.pGenRowID = GenProdSubCatg.chrVal1 " & _
            " Where 1=1 "
        'Order By
        strSql &= "Order By Target_Date Desc, Completion_Date Desc, tbl.ActivityID, SR.pRowID Desc"
        ' ==============================================================================================
        ds = CommonFxn.GetData(strSql)
        ExceptionReportingALLSR = ds.Tables(0)
    End Function
    Public Function ExceptionReportingSR() As DataTable
        Dim strSql, strValue, strActivityID, arrSubAct() As String
        Dim intExceptionType As Integer

        strReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Alerts & Exceptions"

        ' -- Set Role --------------------------------------------
        intExceptionType = Val(arrParamString(26))
        strActivityID = Replace(Trim(arrParamString(96)), "'", "")
        arrSubAct = Trim(Replace(arrParamString(98), "'", "")).Split("~")
        ' -- End - Set Role --------------------------------------

        ' == Base Query ================================================================================
        strSql = BuildSRTnAExceptionsQuery(intExceptionType, Replace(Trim(arrParamString(97)), "'", ""), Val(arrParamString(24)) = 0)     ' Trim(arrParamString(2)) = "")

        strSql = " Select /* gdActivity.MainDescr As Activity_, */ " & _
            " SmplTnA.recDt As Activity_ModifyDt, Activity_ = lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End), " & _
            " SmplTnA.EstimatedDt As Target_Date, SmplTnA.ActualDt As Completion_Date, " & _
            " Status = (Case When tbl.ExceptionType > 3 Then 'Recently done' Else (Case When DateDiff(day, SmplTnA.EstimatedDt, getdate()) >= 0 Then 'Overdue' Else 'Pending' End) End), " & _
            " Role_ = (Case When tbl.ExceptionType = 0 Then 'Self' " & _
            "           When tbl.ExceptionType = 2 Or tbl.ExceptionType = 5 Then 'Coordinator' " & _
            "           When tbl.ExceptionType = 3 Or tbl.ExceptionType = 6 Then 'Management' " & _
            "           Else 'Team' " & _
            "       End), " & _
            " " & _
            " SR.pRowID As SR_No, ISNULL(seas.MainDescr,'') As Season_, ISNULL(GenTheme.MainDescr,'') As Theme_, " & _
            " SR.RqstDT As Sample_Request_Date, SR.ReqdDt As Required_by, " & _
            " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Ven.DisplayName,'') as Vendor, " & _
            " ISNULL(team.TeamDescr,'') As Team_, ISNULL(mrST.UserName,'') as M_R, " & _
            " ItemMst.ItemNo As Item_Code, ISNULL(ItemMst.IntroCode,'') As IntroCode, ISNULL(ItemMst.IntroCode2,'') As IntroCode2, " & _
            " ISNULL(ItemMst.ItemBriefDescr,'') As ItemBriefDescr, " & _
            " ISNULL(GenColor.MainDescr,'') As Color_, ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As Size_, " & _
            " ISNULL(SR.CustRefNo,'') As Customer_Item_Reference, ISNULL(SR.VenRefNo,'') As Vendor_Item_Reference, " & _
            " SR.ItemDescr As Item_Description, SR.SQty As Qty_to_Sample, " & _
            " ISNULL(GenProdCatg.MainDescr,'') As Product_Category, ISNULL(GenProdSubCatg.MainDescr,'') As Product_Sub_Category, ISNULL(GenProd.MainDescr,'') As Product_, " & _
            " SR.ICBM As Item_CBM, SR.IWt As Item_Weight, " & _
            " ISNULL(Dept.MainDescr,'') as Department, " & _
            " ISNULL(buyer.DisplayName,'') as Buyer, " & _
            " ISNULL(merch.DisplayName,'') as Vendor_Contact, " & _
            " ISNULL(teamCo.UserName,'') As Coordinator, ISNULL(qrST.UserName,'') as Q_R, " & _
            " ISNULL(lrST.UserName,'') as L_R, ISNULL(qpaST.UserName,'') as Q_P_A, " & _
            " ISNULL(ItemMst.DesignerID,'') As DesignerID, ISNULL(CustDesigner.DisplayName,'') as Technician, " & _
            " ISNULL(ItemMst.ProductManagerID,'') As ProductManagerID, ISNULL(CustProductManager.DisplayName,'') as Product_Manager, " & _
            " Master_Pack_ = (Case LTRIM(RTRIM(SR.OPDescr)) When '' Then '' Else Substring(SR.OPDescr,3,100) " & _
            "               +' '+ (Case Substring(SR.OPDescr,1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " SR.OPCBM As Master_Pack_CBM, SR.OPQty As No_of_Items_per_Master_Pack, SR.OPWt As Master_Pack_Weight, " & _
            " SR.IPDescr As Inner_Pack_Specifications, SR.IPQty As No_of_Items_per_Inner_Pack, " & _
            " SR.IPCBM As Inner_Pack_CBM, SR.IPWt As Inner_Pack_Weight,  " & _
            " SR.VendorTargetDt As Vendor_Target, SR.TnAEndDt As Sampling_End_Date, " & _
            " SR.RecvdDt As Original_Request_Receipt, " & _
            " " & _
            " tbl._H_RowID " & _
            " From (" & strSql & ") tbl " & _
            " Inner Join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
            " Inner Join SmplTnA on SmplTnA.SRID = tbl._H_RowID And SmplTnA.ActivityID = tbl.ActivityID " & _
            " Inner Join SampleRqstHdr SR on SR.pRowID = SmplTnA.SRID " & _
            " Left join sysData22 gdSubAct on gdSubAct.GenID = '46' And Convert(int,gdSubAct.MainID) = gdActivity.numVal3 And gdSubAct.SubID = tbl.SubActivityID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = SR.CustomerID " & _
            " Left Join AssoContact buyer On buyer.pRowID = SR.CustBuyerID " & _
            " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
            "            And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SR.CustDeptID " & _
            " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = SR.VendorID " & _
            " Left Join AssoContact merch On merch.pRowID = SR.VenMerchID " & _
            " Left Join TeamHdr team on team.pRowID = SR.TeamID " & _
            " Left Join UserMaster teamCo on teamCo.pUserID = team.CoUserID " & _
            " Left Join SubTeamHeader mrST on mrST.pRowID = SR.MRTeam " & _
            " Left Join SubTeamHeader qrST on qrST.pRowID = SR.QRID " & _
            " Left Join SubTeamHeader lrST on lrST.pRowID = SR.LRID " & _
            " Left Join SubTeamHeader qpaST on qpaST.pRowID = SR.QPAID " & _
            " Left Join ItemMst ItemMst On ItemMst.pRowID = SR.ItemID " & _
            " Left join GenMst GenTheme On GenTheme.pGenRowID = ISNULL(SR.ThemeID,ItemMst.ThemeID) " & _
            " Left Join GenSizeGroupMst On GenSizeGroupMst.pRowID = SR.SizeID " & _
            " Left Join GenMst GenColor On GenColor.pGenRowID = SR.ColorID " & _
            " Left Join GenMst seas On seas.pGenRowID = SR.SeasonID " & _
            " Left join GenMst GenProd On GenProd.pGenRowID = ItemMst.ProdID  " & _
            " Left join GenMst GenProdSubCatg On GenProdSubCatg.pGenRowID = GenProd.chrVal3 " & _
            " Left join GenMst GenProdCatg On GenProdCatg.pGenRowID = GenProdSubCatg.chrVal1 " & _
            " Left Join AssoContact CustDesigner On CustDesigner.AssoID = ItemMst.CustomerID AND CustDesigner.pRowID = ItemMst.DesignerID  " & _
            " Left Join AssoContact CustProductManager On CustProductManager.AssoID = ItemMst.CustomerID AND CustProductManager.pRowID = ItemMst.ProductManagerID " & _
            " Where 1=1 "
        If Trim(strActivityID) <> "" Then strSql &= " And tbl.ActivityID = '" & strActivityID & "' "
        If arrSubAct.Length > 1 Then
            If Trim(arrSubAct(1)) <> "" Then strSql &= " And Convert(int,gdSubAct.MainID) = " & Val(arrSubAct(0)) & " And tbl.SubActivityID = '" & Trim(arrSubAct(1)) & "' "
        End If
        If intExceptionType < 9 Then strSql &= " And tbl.ExceptionType = " & intExceptionType & " "
        ' ==============================================================================================

        ' '' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1                  ' 1 - Sample Request Date
                strValue = "SR.RqstDt"
            Case 2                  ' 2 - Original Request Date
                strValue = "SR.RecvdDt"
            Case 7                  ' 7 - T & A Delivery Target Date
                strValue = "SR.TnAEndDt"
            Case 11                  ' 11 - Required by Date
                strValue = "SR.ReqdDt"
            Case 12                  ' 12 - Vendor Target Date
                strValue = "SR.VendorTargetDt"
            Case 21                  ' 21 - Activity Target Date
                strValue = "SmplTnA.EstimatedDt"
            Case 22                  ' 22 - Activity Completion Date
                strValue = "SmplTnA.ActualDt"
            Case 91                  ' 91 - Status Changed
                strValue = "SR.recStatusDt"
            Case 98                 ' 98 - Date Modified 
                strValue = "SR.recDt"
            Case 99                  ' 99 - Date of Creation
                strValue = "SR.recAddDt"
            Case 100                  ' 99 - Date of Creation
                strValue = "SmplTnA.ediDt"
            Case Else       ' ALL
                strValue = ""
        End Select
        If Trim(strValue) <> "" Then
            strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        End If
        ' -- End - Period ----------------------------------------

        ' -- Search ----------------------------------------------
        If Trim(arrParamString(45)) <> "" Then
            strSql &= " And ( SR.pRowID like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or SR.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(arrParamString(45)), 3), "'", "''") & "%' " & _
                " Or ISNULL(seas.MainDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(Dept.MainDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(buyer.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(merch.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " " & _
                " Or ISNULL(team.TeamDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(mrST.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(qrST.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(lrST.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(qpaST.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " " & _
                " Or ISNULL(ItemMst.ItemNo,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(ItemMst.ItemNo,'') like '%" & Replace(FrontObject.PadZeros(Trim(arrParamString(45)), 2), "'", "''") & "%' " & _
                " Or ISNULL(GenColor.MainDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(GenSizeGroupMst.SizeGroupDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(ItemMst.ItemDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(GenProdCatg.MainDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(GenProdSubCatg.MainDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(GenProd.MainDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " " & _
                " Or ISNULL(SR.ItemDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(SR.CustRefNo,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                " Or ISNULL(SR.VenRefNo,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                "   ) "
        End If
        ' -- End - Search ----------------------------------------

        ' '' -- Selection Criteria ----------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSql &= FrontObject.GetMultiSelectionHelp("SR.CustomerID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.CustBuyerID", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.CustDeptID", Trim(arrParamString(84)))

        ' Vendor; Vendor Contact; Vendor Country
        strSql &= FrontObject.GetMultiSelectionHelp("SR.VendorID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.VenMerchID", Trim(arrParamString(85)))

        ' Product Category
        strSql &= FrontObject.GetMultiSelectionHelp("GenProdSubCatg.chrVal1", Trim(arrParamString(86)))

        ' Product
        strSql &= FrontObject.GetMultiSelectionHelp("ItemMst.ProdID", Trim(arrParamString(87)))

        ' Team; MR; QR; LR; QPA
        strSql &= FrontObject.GetMultiSelectionHelp("SR.TeamID", Trim(arrParamString(88)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.MRTeam", Trim(arrParamString(89)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.QRID", Trim(arrParamString(90)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.LRID", Trim(arrParamString(91)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.QPAID", Trim(arrParamString(92)))

        ' Season; Currency; Price Term
        strSql &= FrontObject.GetMultiSelectionHelp("SR.SeasonID", Trim(arrParamString(93)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.CurrencyID", Trim(arrParamString(94)))
        strSql &= FrontObject.GetMultiSelectionHelp("SR.PriceTermID", Trim(arrParamString(95)))
        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        If Val(arrParamString(24)) = 100 Then '100 Added by Vivek For ACBrother 30-March-2016
            strSql &= "  And  SmplTnA.ediDt is not Null "
        End If
        'Order By
        strSql &= "Order By "
        If Val(arrParamString(24)) = 100 Then '100 Added by Vivek For ACBrother 30-March-2016
            strSql &= " SmplTnA.ediDt Desc, "
        End If
        strSql &= "Target_Date Desc, Completion_Date Desc, tbl.ActivityID, SR.pRowID Desc"
        ds = CommonFxn.GetData(strSql)
        ExceptionReportingSR = ds.Tables(0)
    End Function

#Region " Build SR Exceptions Query "
    Public Function BuildSRTnAExceptionsQuery(Optional ByVal intExceptionType As Integer = 9, Optional ByVal strBSRDEQUserID As String = "", Optional ByVal blnUseConfig As Boolean = True) As String
        Dim strQry As String = ""
        Dim intBSRDEQContactType As Int16
        Dim dtUserInfo As DataTable

        ' --- Initialize User Variables --------------
        If Trim(strBSRDEQUserID) = "" Or Not CommonFxn.GetOption("401090025") Then strBSRDEQUserID = UserID
        dtUserInfo = CommonFxn.User.GetUserInfo(strBSRDEQUserID)
        If IsNothing(dtUserInfo) OrElse dtUserInfo.Rows.Count < 1 Then Return ""
        intBSRDEQContactType = dtUserInfo.Rows(0).Item("ContactType")
        ' --------------------------------------------

        ' ============== Build SR Query ======================================================================
        If intBSRDEQContactType > 0 Then          ' Customer And Vendor
            strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildSRTnAExceptionsView(0, 10 * intBSRDEQContactType, strBSRDEQUserID, False, blnUseConfig)
            strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildSRTnAExceptionsView(1, 10 * intBSRDEQContactType, strBSRDEQUserID, False, blnUseConfig)
        Else                                                    ' Employees
            ' --- Self (Exceptions) ----------------------
            If intExceptionType = 0 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildSRTnAExceptionsView(0, 0, strBSRDEQUserID, False, blnUseConfig)
            ' --- Team (Exceptions) ----------------------
            If intExceptionType = 1 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildSRTnAExceptionsView(0, 1, strBSRDEQUserID, False, blnUseConfig)
            ' --- Coordinator (Exceptions) ---------------
            If intExceptionType = 2 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildSRTnAExceptionsView(0, 2, strBSRDEQUserID, False, blnUseConfig)
            ' --- Senior Management (Exceptions) ---------
            If intExceptionType = 3 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildSRTnAExceptionsView(0, 3, strBSRDEQUserID, False, blnUseConfig)
            ' --- Team (Intimation) ----------------------
            If intExceptionType = 4 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildSRTnAExceptionsView(1, 1, strBSRDEQUserID, False, blnUseConfig)
            ' --- Coordinator (Intimation) ---------------
            If intExceptionType = 5 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildSRTnAExceptionsView(1, 2, strBSRDEQUserID, False, blnUseConfig)
            ' --- Senior Management (Intimation) ---------
            If intExceptionType = 6 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildSRTnAExceptionsView(1, 3, strBSRDEQUserID, False, blnUseConfig)
            ' --------------------------------------------
            '' --- Get One SR Once ------------------------
            'strQry = " Select tbl1.ActivityTypeID, tbl1.ActivityTypeDescr, tbl1.ActivityID, MIN(tbl1.ExceptionType) As ExceptionType, tbl1._H_RowID " & _
            '    " From (" & strQry & ") tbl1 " & _
            '    " Group by tbl1.ActivityTypeID, tbl1.ActivityTypeDescr, tbl1.ActivityID, tbl1._H_RowID "
            '' --------------------------------------------
        End If
        ' ============== End - Build SR Query ================================================================
        Return strQry
    End Function
    Private Function BuildSRTnAExceptionsView(ByVal intExceptionType As Int16, ByVal intInvolvedAs As Int16, Optional ByVal strBSRDEVUserID As String = "", Optional ByVal blnIncludeALL As Boolean = False, Optional ByVal blnUseConfig As Boolean = True) As String
        Dim strView, strDaysFieldName, strBSRDEVContactID, strBSRDEVAssoContactID As String
        Dim intSQLExceptionType, intBSRDEVContactType, intBSRDEVIsSrMgmt As Integer

        ' --- Initialize Variables -----------------------------------------------------------------------------
        intBSRDEVContactType = 0 : intBSRDEVIsSrMgmt = 0
        strBSRDEVContactID = "" : strBSRDEVAssoContactID = ""
        If Not blnIncludeALL Then
            If Trim(strBSRDEVUserID) = "" Or Not CommonFxn.GetOption("401090025") Then strBSRDEVUserID = UserID
        End If

        If intInvolvedAs < 10 Then
            intSQLExceptionType = (IIf(intExceptionType = 1, 3, 0) + intInvolvedAs)
        Else
            intSQLExceptionType = IIf(intExceptionType = 1, 8, 7)
            If Not blnIncludeALL Then
                strBSRDEVContactID = CommonFxn.User.GetUserInfo(strBSRDEVUserID, intBSRDEVContactType, intBSRDEVIsSrMgmt, strBSRDEVAssoContactID)
            End If
        End If

        strDaysFieldName = IIf(intExceptionType = 1, "IntimationDays", "ExceptionDays") & Format(intInvolvedAs, "0")
        ' ------------------------------------------------------------------------------------------------------

        ' --- Activities ---------------------------------------------------------------------------------------
        strView = " Select '047' As ActivityTypeID, '" & Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Tracking", "'", "''") & "' As ActivityTypeDescr, " & _
            " SmplTnA.ActivityID, Convert(char(2),'') As SubActivityID, SmplTnA.SRID As _H_RowID, " & _
            " " & intSQLExceptionType & " As ExceptionType " & _
            " From SmplTnA "
        If blnUseConfig Then
            strView &= " Inner Join sysAlertConfig sys on sys.AlertType = '047' And sys.ActivityGenID = SmplTnA.ActivityID " & _
                "           And sys." & strDaysFieldName & " is not null And ActivityHCID is null "
        End If
        strView &= " Inner JOIN SampleRqstHdr SRHdr on SRHdr.pRowID = SmplTnA.SRID " & _
            " Where Convert(int,SRHdr.Status) < 20 "

        If blnUseConfig Then
            If intExceptionType = 1 Then        ' Intimation
                strView &= " And SmplTnA.ActualDt is not null " & _
                    " And DateDiff(day, getdate(), SmplTnA.ActualDt) >= 0-sys." & strDaysFieldName & " " & _
                    " And DateDiff(day, getdate(), SmplTnA.ActualDt) <= 0 "
            Else                                ' Exception
                strView &= " And DateDiff(day, getdate(), SmplTnA.EstimatedDt) <= 0-sys." & strDaysFieldName & " And SmplTnA.ActualDt is null"
                'If Val(arrParamString(24)) = 100 Then

                'Else
                '    strView &= "And SmplTnA.ActualDt is null "
                'End If

            End If
        Else
            If intExceptionType = 1 Then        ' Intimation
                strView &= " And SmplTnA.ActualDt is not null "
                If Val(arrParamString(24)) = 22 Then
                    strView &= " And SmplTnA.ActualDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, SmplTnA.ActualDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End If
                If Val(arrParamString(24)) = 100 Then
                    strView &= " And SmplTnA.ediDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, SmplTnA.ediDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End If
            Else                                ' Exception
                'If Val(arrParamString(24)) = 100 Then

                'Else
                strView &= " And SmplTnA.ActualDt is null "
                'If
                If Val(arrParamString(24)) = 21 Then
                    strView &= " And SmplTnA.EstimatedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, SmplTnA.EstimatedDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End If
            End If
        End If

        If Not blnIncludeALL Then
            If intInvolvedAs >= 10 Then           ' Customer Or Vendor
                strView &= " And SmplTnA.JointResponsibilityID = " & intBSRDEVContactType & " "
                If intBSRDEVContactType = 1 Then          ' Customer
                    strView &= " And SRHdr.CustomerID = '" & strBSRDEVContactID & "' "
                    If Trim(strBSRDEVAssoContactID) <> "" Then strView &= " And SRHdr.CustBuyerID = '" & Trim(strBSRDEVAssoContactID) & "' "
                ElseIf intBSRDEVContactType = 2 Then      ' Vendor
                    strView &= " And SRHdr.VendorID = '" & strBSRDEVContactID & "' "
                    If Trim(strBSRDEVAssoContactID) <> "" Then strView &= " And SRHdr.VenMerchID = '" & Trim(strBSRDEVAssoContactID) & "' "
                End If

            ElseIf intInvolvedAs = 0 Then           ' Self
                strView &= " And SmplTnA.SubTeamID in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = SmplTnA.SubTeamID And sd.UserID = '" & strBSRDEVUserID & "') "
            Else
                strView &= " And SmplTnA.SubTeamID not in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = SmplTnA.SubTeamID And sd.UserID = '" & strBSRDEVUserID & "') "
                If intInvolvedAs = 2 Then           ' Coordinator
                    strView &= " And SRHdr.TeamID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '00' And sd.SubTeamID = SRHdr.TeamID And sd.UserID = '" & strBSRDEVUserID & "') "
                ElseIf intInvolvedAs = 3 Then       ' Senior Management
                    strView &= " And '" & strBSRDEVUserID & "' in (Select sd.UserID From UserTeams sd where sd.UserType = '05' And sd.UserID = '" & strBSRDEVUserID & "') "
                Else                                ' Team
                    strView &= " And ( " & _
                        "	SRHdr.MRTeam in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '01' And sd.SubTeamID = SRHdr.MRTeam And sd.UserID = '" & strBSRDEVUserID & "') " & _
                        "	Or SRHdr.QRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '03' And sd.SubTeamID = SRHdr.QRID And sd.UserID = '" & strBSRDEVUserID & "') " & _
                        "	Or SRHdr.LRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '02' And sd.SubTeamID = SRHdr.LRID And sd.UserID = '" & strBSRDEVUserID & "') " & _
                        "	Or SRHdr.QPAID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '04' And sd.SubTeamID = SRHdr.QPAID And sd.UserID = '" & strBSRDEVUserID & "') " & _
                        "   ) "
                End If
            End If
        End If
        strView &= " Group by SmplTnA.ActivityID, SmplTnA.SRID "
        ' ------------------------------------------------------------------------------------------------------

        ' --- Sub Activities -----------------------------------------------------------------------------------
        If intExceptionType = 1 Then        ' Intimation
            strView = " Select '047' As ActivityTypeID, '" & Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Tracking", "'", "''") & "' As ActivityTypeDescr, " & _
                " SmplTnA.ActivityID, SmplSubTnA.SubActDueID As SubActivityID, SmplTnA.SRID As _H_RowID, " & _
                " " & intSQLExceptionType & " As ExceptionType " & _
                " From SmplTnA " & _
                " Inner Join SmplTnASubActDtl SmplSubTnA on SmplSubTnA.SmplTnAID = SmplTnA.pRowID "

            If blnUseConfig Then
                strView &= " Inner Join sysAlertConfig sys on sys.AlertType = '047' And sys.ActivityGenID = SmplTnA.ActivityID " & _
                    "           And sys." & strDaysFieldName & " is not null And sys.ActivityHCID = SmplSubTnA.SubActDueID "
            End If
            strView &= " Inner JOIN SampleRqstHdr SRHdr on SRHdr.pRowID = SmplTnA.SRID " & _
                " Inner JOIN GenMst gdAct on gdAct.pGenRowID = SmplTnA.ActivityID " & _
                " Inner Join sysData22 gdSubAct on gdSubAct.GenID = '46' And Convert(int, gdSubAct.MainID) = gdAct.numVal3 And gdAct.numVal3 Between 5 And 8 And gdSubAct.SubID = SmplSubTnA.SubActDueID " & _
                " Where Convert(int,SRHdr.Status) < 20 "
            If blnUseConfig Then
                strView &= " And SmplSubTnA.SubActActualDt is not null " & _
                    " And DateDiff(day, getdate(), SmplSubTnA.SubActActualDt) >= 0-sys." & strDaysFieldName & " " & _
                    " And DateDiff(day, getdate(), SmplSubTnA.SubActActualDt) <= 0 "
            Else
                strView &= " And SmplSubTnA.SubActActualDt is not null "
                If Val(arrParamString(24)) = 22 Then
                    strView &= " And SmplSubTnA.SubActActualDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, SmplSubTnA.SubActActualDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End If
            End If

            If Not blnIncludeALL Then
                If intInvolvedAs >= 10 Then           ' Customer Or Vendor
                    strView &= " And (gdSubAct.Priviledge = " & intBSRDEVContactType & " Or SmplSubTnA.SubActNextDueID = '99')"
                    If intBSRDEVContactType = 1 Then          ' Customer
                        strView &= " And SRHdr.CustomerID = '" & strBSRDEVContactID & "' "
                        If Trim(strBSRDEVAssoContactID) <> "" Then strView &= " And SRHdr.CustBuyerID = '" & Trim(strBSRDEVAssoContactID) & "' "
                    ElseIf intBSRDEVContactType = 2 Then      ' Vendor
                        strView &= " And SRHdr.VendorID = '" & strBSRDEVContactID & "' "
                        If Trim(strBSRDEVAssoContactID) <> "" Then strView &= " And SRHdr.VenMerchID = '" & Trim(strBSRDEVAssoContactID) & "' "
                    End If
                ElseIf intInvolvedAs = 0 Then           ' Self
                    strView &= " And SmplTnA.SubTeamID in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = SmplTnA.SubTeamID And sd.UserID = '" & strBSRDEVUserID & "') "
                Else
                    strView &= " And SmplTnA.SubTeamID not in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = SmplTnA.SubTeamID And sd.UserID = '" & strBSRDEVUserID & "') "
                    If intInvolvedAs = 2 Then           ' Coordinator
                        strView &= " And SRHdr.TeamID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '00' And sd.SubTeamID = SRHdr.TeamID And sd.UserID = '" & strBSRDEVUserID & "') "
                    ElseIf intInvolvedAs = 3 Then       ' Senior Management
                        strView &= " And '" & strBSRDEVUserID & "' in (Select sd.UserID From UserTeams sd where sd.UserType = '05' And sd.UserID = '" & strBSRDEVUserID & "') "
                    Else                                ' Team
                        strView &= " And ( " & _
                            "	SRHdr.MRTeam in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '01' And sd.SubTeamID = SRHdr.MRTeam And sd.UserID = '" & strBSRDEVUserID & "') " & _
                            "	Or SRHdr.QRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '03' And sd.SubTeamID = SRHdr.QRID And sd.UserID = '" & strBSRDEVUserID & "') " & _
                            "	Or SRHdr.LRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '02' And sd.SubTeamID = SRHdr.LRID And sd.UserID = '" & strBSRDEVUserID & "') " & _
                            "	Or SRHdr.QPAID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '04' And sd.SubTeamID = SRHdr.QPAID And sd.UserID = '" & strBSRDEVUserID & "') " & _
                            "   ) "
                    End If
                End If
            End If
            strView &= " Group by SmplTnA.ActivityID, SmplSubTnA.SubActDueID, SmplTnA.SRID "
        Else                                ' Exception
            strView &= " UNION Select '047' As ActivityTypeID, '" & Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Tracking", "'", "''") & "'  As ActivityTypeDescr, " & _
                " SmplTnA.ActivityID, SmplTnA.SubActDueID As SubActivityID, SmplTnA.SRID As _H_RowID, " & _
                " " & intSQLExceptionType & " As ExceptionType " & _
                " From SmplTnA "
            If blnUseConfig Then
                strView &= " Inner Join sysAlertConfig sys on sys.AlertType = '047' And sys.ActivityGenID = SmplTnA.ActivityID " & _
                    "           And sys." & strDaysFieldName & " is not null And sys.ActivityHCID = SmplTnA.SubActDueID "
            End If
            strView &= " Inner JOIN SampleRqstHdr SRHdr on SRHdr.pRowID = SmplTnA.SRID " & _
                " Inner JOIN GenMst gdAct on gdAct.pGenRowID = SmplTnA.ActivityID " & _
                " Inner Join sysData22 gdSubAct on gdSubAct.GenID = '46' And Convert(int, gdSubAct.MainID) = gdAct.numVal3 " & _
                "           And gdAct.numVal3 Between 5 And 8 And gdSubAct.SubID = SmplTnA.SubActDueID " & _
                " Where Convert(int,SRHdr.Status) < 20 "
            If blnUseConfig Then
                strView &= " And DateDiff(day, getdate(), SmplTnA.EstimatedDt) <= 0-sys." & strDaysFieldName & " And SmplTnA.ActualDt is null "
            Else
                strView &= " And SmplTnA.ActualDt is null "
                If Val(arrParamString(24)) = 21 Then
                    strView &= " And SmplTnA.EstimatedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, SmplTnA.EstimatedDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End If
            End If

            If Not blnIncludeALL Then
                If intInvolvedAs >= 10 Then           ' Customer Or Vendor
                    If intBSRDEVContactType = 1 Then          ' Customer
                        strView &= " And SRHdr.CustomerID = '" & strBSRDEVContactID & "' "
                        If Trim(strBSRDEVAssoContactID) <> "" Then strView &= " And SRHdr.CustBuyerID = '" & Trim(strBSRDEVAssoContactID) & "' "
                    ElseIf intBSRDEVContactType = 2 Then      ' Vendor
                        strView &= " And SRHdr.VendorID = '" & strBSRDEVContactID & "' "
                        If Trim(strBSRDEVAssoContactID) <> "" Then strView &= " And SRHdr.VenMerchID = '" & Trim(strBSRDEVAssoContactID) & "' "
                    End If
                ElseIf intInvolvedAs = 0 Then           ' Self
                    strView &= " And SmplTnA.SubTeamID in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = SmplTnA.SubTeamID And sd.UserID = '" & strBSRDEVUserID & "') "
                Else
                    strView &= " And SmplTnA.SubTeamID not in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = SmplTnA.SubTeamID And sd.UserID = '" & strBSRDEVUserID & "') "
                    If intInvolvedAs = 2 Then       ' Coordinator
                        strView &= " And SRHdr.TeamID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '00' And sd.SubTeamID = SRHdr.TeamID And sd.UserID = '" & strBSRDEVUserID & "') "
                    ElseIf intInvolvedAs = 3 Then       ' Senior Management
                        strView &= " And '" & strBSRDEVUserID & "' in (Select sd.UserID From UserTeams sd where sd.UserType = '05' And sd.UserID = '" & strBSRDEVUserID & "') "
                    Else                                ' Team
                        strView &= " And ( " & _
                            "	SRHdr.MRTeam in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '01' And sd.SubTeamID = SRHdr.MRTeam And sd.UserID = '" & strBSRDEVUserID & "') " & _
                            "	Or SRHdr.QRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '03' And sd.SubTeamID = SRHdr.QRID And sd.UserID = '" & strBSRDEVUserID & "') " & _
                            "	Or SRHdr.LRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '02' And sd.SubTeamID = SRHdr.LRID And sd.UserID = '" & strBSRDEVUserID & "') " & _
                            "	Or SRHdr.QPAID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '04' And sd.SubTeamID = SRHdr.QPAID And sd.UserID = '" & strBSRDEVUserID & "') " & _
                            "   ) "
                    End If
                End If
            End If
            strView &= " Group by SmplTnA.ActivityID, SmplTnA.SubActDueID, SmplTnA.SRID "
        End If
        ' ------------------------------------------------------------------------------------------------------

        Return strView
    End Function
#End Region



#End Region

#Region " Build Enquiry Exceptions Query "
    Public Function BuildEnquiryExceptionsQuery(Optional ByVal intExceptionType As Integer = 9, Optional ByVal intAlertLevel As Int16 = 0, Optional ByVal strBPODEQUserID As String = "", Optional ByVal blnUseConfig As Boolean = True) As String
        Dim strQry As String
        Dim intBPODEQContactType As Int16

        strQry = ""

        ' --- Initialize User Variables --------------
        If Trim(strBPODEQUserID) = "" Or Not CommonFxn.GetOption("401089025") Then strBPODEQUserID = UserID
        intBPODEQContactType = CommonFxn.User.GetUserInfo(strBPODEQUserID).Rows(0).Item("ContactType")
        ' --------------------------------------------

        ' ============== Build PO Query ======================================================================
        If intBPODEQContactType > 0 Then          ' Customer And Vendor
            strQry &= ""
        Else                                                    ' Employees
            ' --- Self (Exceptions) ----------------------
            If intExceptionType = 0 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildEnquiryExceptionsView(0, 0, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
            ' --- Team (Exceptions) ----------------------
            If intExceptionType = 1 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildEnquiryExceptionsView(0, 1, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
            ' --- Coordinator (Exceptions) ---------------
            If intExceptionType = 2 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildEnquiryExceptionsView(0, 2, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
            ' --- Senior Management (Exceptions) ---------
            If intExceptionType = 3 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildEnquiryExceptionsView(0, 3, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
            '' --- Team (Intimation) ----------------------
            'If intExceptionType = 4 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildEnquiryExceptionsView(1, 1, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
            '' --- Coordinator (Intimation) ---------------
            'If intExceptionType = 5 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildEnquiryExceptionsView(1, 2, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
            '' --- Senior Management (Intimation) ---------
            'If intExceptionType = 6 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildEnquiryExceptionsView(1, 3, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
            '' --------------------------------------------
        End If
        ' ============== End - Build PO Query ================================================================
        Return strQry
    End Function
    Private Function BuildEnquiryExceptionsView(ByVal intExceptionType As Int16, ByVal intInvolvedAs As Int16, Optional ByVal intAlertLevel As Int16 = 0, Optional ByVal strBPODEVUserID As String = "", Optional ByVal blnIncludeALL As Boolean = False, Optional ByVal blnUseConfig As Boolean = True) As String
        Dim sView, strWhere, strDaysFieldName, sHaving As String
        Dim intSQLExceptionType As Integer

        ' --- Initialize Variables -----------------------------------------------------------------------------
        If intInvolvedAs < 10 Then
            intSQLExceptionType = (IIf(intExceptionType = 1, 3, 0) + intInvolvedAs)
        Else : intSQLExceptionType = IIf(intExceptionType = 1, 8, 7)
        End If
        strDaysFieldName = IIf(intExceptionType = 1, "IntimationDays", "ExceptionDays") & intInvolvedAs
        ' ------------------------------------------------------------------------------------------------------

        If Not blnIncludeALL Then
            If Trim(strBPODEVUserID) = "" Or Not CommonFxn.GetOption("401089025") Then strBPODEVUserID = UserID

            If intInvolvedAs >= 10 Then           ' Customer Or Vendor
                strWhere = " "
            ElseIf intInvolvedAs = 0 Then           ' Self
                strWhere = " And en.MRTeam in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = en.MRTeam And sd.UserID = '" & strBPODEVUserID & "') "
            Else
                strWhere = " And en.MRTeam not in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = en.MRTeam And sd.UserID = '" & strBPODEVUserID & "') "
                If intInvolvedAs = 2 Then       ' Coordinator
                    strWhere &= " And en.TeamID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '00' And sd.SubTeamID = en.TeamID And sd.UserID = '" & strBPODEVUserID & "') "
                ElseIf intInvolvedAs = 3 Then       ' Senior Management
                    strWhere &= " And '" & strBPODEVUserID & "' in (Select sd.UserID From UserTeams sd where sd.UserType = '05' And sd.UserID = '" & strBPODEVUserID & "') "
                Else                                ' Team
                    strWhere &= " And ( " & _
                        "	en.MRTeam in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '01' And sd.SubTeamID = en.MRTeam And sd.UserID = '" & strBPODEVUserID & "') " & _
                        "   ) "
                End If
            End If
        End If

        If intExceptionType <> 1 Then   ' Exception
            If Val(arrParamString(24)) = 3 Then 'Next Follow up date
                If blnUseConfig Then
                    sHaving = " Having DateDiff(day, getdate(), Max(ef.NextFollowUpDt)) <= 0-sys." & strDaysFieldName & " "
                Else
                    sHaving = " Having (Select Count(*) From EnquiryFollowUp Where EnquiryID = en.pRowID And NextFollowUpDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & _
                       "               And DateAdd(d, -1, NextFollowUpDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") > 0 "
                End If
            End If
        End If

        ' ============== Build Query ======================================================================
        sView = " Select '052' As ActivityTypeID, 'Enquiry' As ActivityTypeDescr, sys.sysActivityId As ActivityID, Convert(char(2),'') As SubActivityID, " & _
               " en.pRowID As _H_RowID, " & intSQLExceptionType & " As ExceptionType " & _
               " From Enqury en " & _
               " Left Join EnquiryFollowUp ef On ef.EnquiryID = en.pRowID" & _
               " Left Join sysAlertConfig sys On sys.AlertType = '052' And sys." & strDaysFieldName & " is not null And sys.ActivityHCID is null " & _
               " Left Join sysalertActivity sysA On lTRim(Rtrim(sysA.MainId)) = lTRim(Rtrim(sys.sysActivityId)) " & _
               " Where 1 = 1 And sysA.GenID='052'" & _
               " " & strWhere & _
               " Group by en.pRowID, sys.sysActivityId, sys." & strDaysFieldName & " " & _
               " " & sHaving

        ' ============== End - Build Query ================================================================
        Return sView
    End Function
#End Region

#End Region

#Region " EnqL - Enquiry Listing "
    Public Function EnquiryListing() As DataTable
        Dim strSql, strValue, strSql1 As String
        Dim intExceptionType As Integer

        ' -- Set Role --------------------------------------------
        intExceptionType = Val(arrParamString(27))

        strSql1 = BuildEnquiryExceptionsQuery(intExceptionType, 0, "", Val(arrParamString(24)) = 0)
        If Trim(strSql1) = "" Then Return Nothing

        strSql = " Select en.pRowID, dbo.removeZero(en.pRowID,3) As EnquiryNo, ISNULL(Cust.DisplayName,'') As Customer, ISNULL(Team.TeamDescr,'') As Team, ISNULL(umMR.UserName,'') As MR, ISNULL(gdDept.MainDescr,'') As Department, " & _
                " ISNULL(EnquiryDt, getDate()) As EnquiryDt, " & _
                " ISNULL(gdEnqSource.MainDescr,'') As EnqSource, ISNULL(sd.MainDescr,'') As Status, ISNULL(en.Subject,'') As Subject," & _
                " " & _
                " AttachmentCount = ISNULL((Select Count(enc.pRowID) From Enclosures enc Inner Join EnquiryFollowUp ef On ef.pRowID = enc.ContextID Where enc.ContextType = '98' And ef.EnquiryID = en.pRowID),0), " & _
                " DigitalCount = ISNULL((Select Count(enc.pRowID) From Enclosures enc Inner Join EnquiryFollowUp ef On ef.pRowID = enc.ContextID Where enc.ContextType = '97' And ef.EnquiryID = en.pRowID),0), " & _
                " FollowUpCount = ISNULL((Select Count(ef.pRowID) From EnquiryFollowUp ef Where ef.EnquiryID = en.pRowID),0), " & _
                " " & _
                " NextFollowUpDate = (Select Max(NextFollowUpDt) From EnquiryFollowUp Where EnquiryID = en.pRowID Group by EnquiryID)" & _
                " " & _
                " From (" & strSql1 & ") tbl " & _
                " Inner Join Enqury en On en.pRowID = tbl._H_RowID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = en.CustomerID " & _
                " Left Join AssoDepartment ad On ad.pRowID = en.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = ad.DeptID And gdDept.GenID = '315' " & _
                " Left Join TeamHdr Team On Team.pRowID = en.TeamID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = en.MRTeam " & _
                " Left Join GenMst gdEnqSource On gdEnqSource.pGenRowID = en.EnqSource And gdEnqSource.GenID = '580'" & _
                " Left Join SysData22 sd On sd.MainID = en.Status And sd.GenID = '101' " & _
                " Where 1 = 1 And en.EnquryType = 0 "

        ' -- Advance Search ----------------------------------------

        ' -- Period ----------------------------------------------
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 1              ' 1 - Enquiry Date
                strValue = "EnquiryDt"
                strSql &= " And en." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, en." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            Case 2              ' 2 - FollowUp Date
                strSql &= " And (Select Count(*) From EnquiryFollowUp Where EnquiryID = en.pRowID And FUpDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & _
                    "               And DateAdd(d, -1, FUpDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") > 0 "
            Case 3              ' 3 - Next FollowUp Date
                strSql &= " And (Select Count(*) From EnquiryFollowUp Where EnquiryID = en.pRowID And NextFollowUpDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & _
                    "               And DateAdd(d, -1, NextFollowUpDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") > 0 "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' Search
        strValue = Trim(arrParamString(47))
        If strValue <> "" Then
            strSql &= "AND (en.pRowID like '%" & Replace(Trim(strValue), "'", "") & "%' Or dbo.removeZero(en.pRowID,3) like '%" & FrontObject.removeZeros(Replace(Trim(strValue), "'", ""), 3) & "%' ) "
        End If

        ' Status
        If Trim(arrParamString(25)) <> "" And Val(Trim(arrParamString(25))) <> 99 Then strSql &= " And  en.Status ='" + arrParamString(25) + "'"

        ' Mode Of Communication
        If Trim(arrParamString(26)) <> "" Then strSql &= " And en.EnqSource ='" + Trim(arrParamString(26)) + "'"

        ' Customer; Department; Customer Country
        strSql &= FrontObject.GetMultiSelectionHelp("en.CustomerID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("en.DeptID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(83)), "en.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = en.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

        ' MR;
        strSql &= FrontObject.GetMultiSelectionHelp("en.MRTeam", Trim(arrParamString(84)))

        '' -- End - Selection Criteria ----------------------------

        strSql &= " Order By en.EnquiryDt desc, en.pRowID Desc"

        ds = CommonFxn.GetData(strSql)
        EnquiryListing = ds.Tables(0)
    End Function
#End Region
End Class
