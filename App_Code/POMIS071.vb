Imports Microsoft.VisualBasic

Public Class POMIS071
    Private CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon
    Private POFxn As POClass
    Dim intDtFormat As Int16

    Dim strRepID, strYValueDivisor, strJoinON, strAddOnWhere, strURepID As String
    Dim arrParamInfo(), strSelCriteria(4), strXCaption(2), strXValue(2), strXValueIdx(2) As String

    Public Sub New(ByVal objCommon As CommonLayer.Common, ByVal strRepoID As String, ByVal strSelectionCriteria As String, Optional ByVal URepID As String = "")
        Dim intLoop As Integer
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
        POFxn = New POClass(CommonFxn)
        intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

        arrParamInfo = strSelectionCriteria.Split("|")
        If arrParamInfo.Length < 120 Then ReDim Preserve arrParamInfo(119)
        For intLoop = 81 To 119
            If Trim(arrParamInfo(intLoop)) <> "" And InStr(Trim(arrParamInfo(intLoop)), "'") < 1 Then
                arrParamInfo(intLoop) = "'" & arrParamInfo(intLoop) & "'"
            End If
        Next
        strRepID = strRepoID
        strURepID = URepID
    End Sub

    Public Function POMIS() As String
        Dim strQuery As String

        strYValueDivisor = "1"
        strSelCriteria(0) = "" : strSelCriteria(1) = "" : strSelCriteria(2) = "" : strSelCriteria(3) = "" : strSelCriteria(4) = ""
        ' =================== Load Variables ======================================================================
        ' -- Report Criteria -----------------------------------------------
        Select Case Val(arrParamInfo(21))
            Case 11                 ' Open Only
                strSelCriteria(2) &= "Open Orders (Open or On Hold, which are balance to ship)"
            Case 50                 ' Cancelled POs only
                strSelCriteria(2) &= "Orders Cancelled or Short Shipped"
            Case 65                 ' Shipped Only
                strSelCriteria(2) &= "Orders actually Shipped"
            Case Else               ' Total Business
                strSelCriteria(2) &= "Total Business (Shipped + Balance to Ship)"
        End Select
        ' ------------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------

        ' -- Period Range --------------------------------------------------
        If Val(arrParamInfo(24)) = 1 Then       ' Order Booking - Receipt Period
            strSelCriteria(1) &= "Order Booking"
        Else                                    ' Shippment - Target / Actual
            strSelCriteria(1) &= "Shipment Target / Actual"
        End If
        ' ------------------------------------------------------------------

        ' -- If Cell Data is Value -----------------------------------------
        If Val(arrParamInfo(30)) > 5 Then
            strSelCriteria(0) &= "Unit(s)"
        Else
            strSelCriteria(0) &= IIf(Val(arrParamInfo(30)) = 2, "INR ", "US $ ") & "Value"
            ' -- Precision -----------------------------------------------------
            strYValueDivisor = " (" & IIf(Val(arrParamInfo(30)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)") _
                & " / " & Format(Val(arrParamInfo(29)), "0") & ") "
            ' ------------------------------------------------------------------

            ' -- Currency Conversion -------------------------------------------
            strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                    " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID " & _
                    " 			From GenCurrecyMst gdCurr1 Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                    "               And " & IIf(Val(arrParamInfo(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                    "           Order by ConvDate Desc) "
            ' ------------------------------------------------------------------

            ' -- Precision -----------------------------------------------------
            Select Case Val(arrParamInfo(29))
                Case 1000
                    strSelCriteria(0) &= " in Thousands"
                Case 100000
                    strSelCriteria(0) &= " in Lacs"
                Case 1000000
                    strSelCriteria(0) &= " in Millions"
                Case 10000000
                    strSelCriteria(0) &= " in Crores"
                Case 1000000000
                    strSelCriteria(0) &= " in Billions"
            End Select
            ' ------------------------------------------------------------------
        End If
        ' =========================================================================================================

        ' =================== Load PO Statistics ==================================================================
        If Trim(strSelCriteria(2)) <> "" Then strSelCriteria(2) = "Selection Criteria: " & strSelCriteria(2)

        ' Get Captions
        strQuery = " Select '" & Trim(CommonFxn.SystemValues.Item("CompanyName")) & "' as CompanyName, " & _
            " Convert(image,null) As CompanyImage, " & _
            " '" & Replace(Trim(strXCaption(0)), "'", "''") & "' As XCaption1, " & _
            " '" & Replace(Trim(strXCaption(1)), "'", "''") & "' As XCaption2, " & _
            " '" & Replace(Trim(strXCaption(2)), "'", "''") & "' As XCaption3, " & _
            " '" & Replace(Trim(strSelCriteria(0)), "'", "''") & "' As SelCriteria0, " & _
            " '" & Replace(Trim(strSelCriteria(1)), "'", "''") & "' As SelCriteria1, " & _
            " '" & Replace(Trim(strSelCriteria(2)), "'", "''") & "' As SelCriteria2, " & _
            " '" & Replace(Trim(strSelCriteria(3)), "'", "''") & "' As SelCriteria3, " & _
            " '" & Replace(Trim(strSelCriteria(4)), "'", "''") & "' As SelCriteria4, " & _
            " Convert(datetime, " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(1), intDtFormat) & ") As YCaption11, " & _
            " Convert(datetime, " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(4), intDtFormat) & ") As YCaption12, " & _
            " Convert(datetime, " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(2), intDtFormat) & ") As YCaption21, " & _
            " Convert(datetime, " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(3), intDtFormat) & ") As YCaption22 "
        ' =========================================================================================================

        ' =================== Build Queries =======================================================================
        strQuery &= "           " & Chr(253) & "            " & _
            " Select tbl.XValue1, tbl.XValue2, tbl.XValue3, "

        If strRepID = "MIS072" Then           ' PO Growth Comparison 
            strQuery &= " SUM(tbl.YValue1) As YValue1, SUM(tbl.YValue2) As YValue2, "
        Else                                    ' PO Periodic Comparison 
            strQuery &= " SUM(tbl.YValue1) As YValue1, 0 As YValue2, "
        End If
        strQuery &= " tbl.YCaption, tbl.YValue " & _
            " From ( " & BuildQuery() & " ) tbl " & _
            " Group by tbl.XValue1, tbl.XValue2, tbl.XValue3, tbl.YCaption, tbl.YValue " & _
            " Order By XValue1, XValue2, XValue3, YValue, YCaption "
        ' =========================================================================================================

        ' ============ Get Data for the Previously Configured Report ==============================================
        strQuery &= "            " & Chr(253) & "            " & _
            " Select RepName, ReportFooter " & _
            " From UserReports " & _
            " Where pRowID = '" & Trim(strURepID) & "' "
        ' =========================================================================================================

        Return strQuery
    End Function

#Region " Build One Query "
    Private Function BuildQuery() As String
        Dim strQry, strYValue, strDateField, strWhere, strValue, strValue1 As String

        strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = ""

        ' -- Cell Value ----------------------------------------------------
        If Val(arrParamInfo(30)) > 5 Then       ' Qty
            strYValue = " ISNULL(POMIS.Qty,0) "
        Else                                    ' Value
            strYValue = "(" & " ISNULL(POMIS.Value,0) " & "*" & strYValueDivisor & ")"
        End If
        ' ------------------------------------------------------------------

        ' -- Date Field ----------------------------------------------------
        If Val(arrParamInfo(24)) = 1 Then       ' Order Booking - Receipt Period
            strDateField = "POMIS.OrdBookDt"
        Else                                    ' Shippment - Target / Actual
            strDateField = "POMIS.Dt"
        End If
        ' ------------------------------------------------------------------

        ' -- Where Clause --------------------------------------------------
        Select Case Val(arrParamInfo(21))
            Case 11                 ' Open Only
                strWhere = " And POMIS.Status = 0 "
            Case 50                 ' Cancelled POs only
                strWhere = " And POMIS.Status = 50 "
            Case 65                 ' Shipped Only
                strWhere = " And POMIS.Status = 65 "
            Case Else               ' Total Business
                strWhere = " And POMIS.Status in (0,65) "
        End Select
        ' ------------------------------------------------------------------

        ' -- Build Query ---------------------------------------------------
        strQry = " Select " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As XValue1, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As XValue2, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As XValue3, "

        If strRepID = "MIS072" Then           ' PO Growth Comparison 
            strQry &= " YValue1 = (CASE When " & strDateField & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(1), intDtFormat) & " " & _
                "                               And DateAdd(d, -1, " & strDateField & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(4), intDtFormat) & " " & _
                "                   Then " & strYValue & " Else 0 End), " & _
                " YValue2 = (CASE When " & strDateField & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(2), intDtFormat) & " " & _
                "                               And DateAdd(d, -1, " & strDateField & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(3), intDtFormat) & " " & _
                "                   Then " & strYValue & " Else 0 End), " & _
                " '' As YCaption, 0 As YValue "
            If Trim(strDateField) <> "" Then
                strWhere &= " And " & strDateField & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(1), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strDateField & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(3), intDtFormat) & " "
            End If
        Else                                    ' PO Periodic Comparison 
            ' Column Value
            strValue = "" : strValue1 = ""
            If Val(arrParamInfo(25)) > 10 Then      ' Yearly
                strValue = "DatePart(yy, " & strDateField & ")" : strValue1 = "STR(DatePart(yy, " & strDateField & "),4)"
            Else
                If Val(arrParamInfo(25)) = 2 Then           ' Quarterly
                    strValue = " (DatePart(yy, " & strDateField & ") * 100) + DatePart(qq, " & strDateField & ") "
                    strValue1 = " STR(DatePart(qq, " & strDateField & "),1) +'/'+ STR(DatePart(yy, " & strDateField & "),4)"
                ElseIf Val(arrParamInfo(25)) = 3 Then       ' Weekly
                    strValue = " (DatePart(yy, " & strDateField & ") * 100) + DatePart(wk, " & strDateField & ") "
                    strValue1 = " STR(DatePart(wk, " & strDateField & "),2) +'/'+ STR(DatePart(yy, " & strDateField & "),4)"
                Else                                        ' Monthly
                    strValue = " (DatePart(yy, " & strDateField & ") * 100) + DatePart(mm, " & strDateField & ") "
                    strValue1 = "Convert(varchar(3), " & strDateField & ", 109) +' '+ STR(DatePart(yy, " & strDateField & "),4)"
                End If
            End If

            strQry &= " (" & strYValue & ") As YValue1, 0 As YValue2, " & _
                " " & strValue1 & " As YCaption, " & strValue & " As YValue "
            If Trim(strDateField) <> "" Then
                strWhere &= " And " & strDateField & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strDateField & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamInfo(3), intDtFormat) & " "
            End If
        End If

        strQry &= " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " " & strJoinON & " " & _
            " Where 1=1 " & strWhere & " " & strAddOnWhere & " "
        ' ------------------------------------------------------------------

        Return strQry
    End Function
#End Region
#Region " Get Additional Criteria "
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        If CommonFxn.User.ContactType = 1 Then          ' Customer
            strSelQry &= " And POHdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
        ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
            strSelQry &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
        Else
            strSelQry &= "   And ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') >= 0 "
        End If
        ' -- End - Team Filter --------------------------------------------

        ' -- Order Type ---------------------------------------------------
        If Val(arrParamInfo(26)) > 0 Then
            strSelQry &= " and POHdr.OrderType = " & (Val(arrParamInfo(28)) - 1) & " "
            strSelCriteria(2) &= IIf(Trim(strSelCriteria(2)) = "", "", "; ") & "Order Type: " & IIf(Val(arrParamInfo(26)) = 3, "Promotional", IIf(Val(arrParamInfo(26)) = 2, "Repeat", "Initial"))
        End If
        ' -- End - Order Type ---------------------------------------------

        ' -- Color Code ---------------------------------------------------
        If Val(arrParamInfo(27)) > 0 Then
            strSelQry &= " And POHdr.ColorID = " & (Val(arrParamInfo(27)) - 1) & " "
            strSelCriteria(2) &= IIf(Trim(strSelCriteria(2)) = "", "", "; ") & "PO Color Level: " & IIf(Val(arrParamInfo(27)) = 3, "Green", IIf(Val(arrParamInfo(27)) = 2, "Yellow", "Red"))
        End If
        ' -- End - Color Code ---------------------------------------------

        ' -- PO Level -----------------------------------------------------
        If Trim(arrParamInfo(28)) <> "" Then
            strSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamInfo(28)) & "' "
            strSelCriteria(2) &= IIf(Trim(strSelCriteria(2)) = "", "", "; ") & "PO Level: " & FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamInfo(28)) & "' ", "MainDescr")
        End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Quick Search --------------------------------------------------
        If Trim(arrParamInfo(47)) <> "" Then
            strSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(Trim(arrParamInfo(47))), "'", "''") & "%' " & _
            " Or POHdr.IIPONo like '%" & Replace(Trim(Trim(arrParamInfo(47))), "'", "''") & "%' " & _
            " Or POHdr.pRowID like '%" & Replace(Trim(Trim(arrParamInfo(47))), "'", "''") & "%' " & _
            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(Trim(arrParamInfo(47))), 3), "'", "''") & "%' " & _
            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(Trim(arrParamInfo(47))), "'", "''") & "%' " & _
            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(Trim(arrParamInfo(47))), "'", "''") & "%' " & _
            " Or POItemHdr.UPCNo like '%" & Replace(Trim(Trim(arrParamInfo(47))), "'", "''") & "%' " & _
            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(Trim(arrParamInfo(47))), "'", "''") & "%' " & _
            " Or " & IIf(Trim(strXValue(0)) = "", "", " Or " & Trim(strXValue(0)) & " like '%" & Replace(Trim(Trim(arrParamInfo(47))), "'", "''") & "%' ") & " " & _
            " Or " & IIf(Trim(strXValue(1)) = "", "", " Or " & Trim(strXValue(1)) & " like '%" & Replace(Trim(Trim(arrParamInfo(47))), "'", "''") & "%' ") & " " & _
            " Or " & IIf(Trim(strXValue(2)) = "", "", " Or " & Trim(strXValue(2)) & " like '%" & Replace(Trim(Trim(arrParamInfo(47))), "'", "''") & "%' ") & " " & _
            "   ) "
        End If
        ' ------------------------------------------------------------------

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Buyer; Department; Customer Country
        If Trim(arrParamInfo(81)) <> "" Then strSelQry &= " And POHdr.CustomerID  " & IIf(InStr(Trim(LCase(arrParamInfo(81))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(81)) & ")")
        If Trim(arrParamInfo(83)) <> "" Then strSelQry &= " And POHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamInfo(83))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(83)) & ")")
        If Trim(arrParamInfo(84)) <> "" Then strSelQry &= " And POHdr.DeptID " & IIf(InStr(Trim(LCase(arrParamInfo(84))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(84)) & ")")
        If Trim(arrParamInfo(85)) <> "" Then strSelQry &= " And POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' " & _
            "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamInfo(85))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(85)) & ") ") & " ) "

        ' Vendor; Vendor Contact; Vendor Country
        If Trim(arrParamInfo(82)) <> "" Then strSelQry &= " And POHdr.VendorID " & IIf(InStr(Trim(LCase(arrParamInfo(82))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(82)) & ")")
        If Trim(arrParamInfo(86)) <> "" Then strSelQry &= " And POHdr.MerchID " & IIf(InStr(Trim(LCase(arrParamInfo(86))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(86)) & ")")
        If Trim(arrParamInfo(87)) <> "" Then strSelQry &= " And POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' " & _
            "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamInfo(87))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(87)) & ") ") & " ) "

        ' Product Category
        If Trim(arrParamInfo(88)) <> "" Then strSelQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            "   And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamInfo(88))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(88)) & ") ") & " ) "

        ' Product
        If Trim(arrParamInfo(89)) <> "" Then strSelQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            "   And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamInfo(89))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(89)) & ") ") & " ) "

        ' Team; MR; QR; LR; QPA
        If Trim(arrParamInfo(90)) <> "" Then strSelQry &= " And POHdr.TeamID  " & IIf(InStr(Trim(LCase(arrParamInfo(90))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(90)) & ")")
        If Trim(arrParamInfo(91)) <> "" Then strSelQry &= " And POHdr.MRTeam " & IIf(InStr(Trim(LCase(arrParamInfo(91))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(91)) & ")")
        If Trim(arrParamInfo(92)) <> "" Then strSelQry &= " And POHdr.QRID " & IIf(InStr(Trim(LCase(arrParamInfo(92))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(92)) & ")")
        If Trim(arrParamInfo(93)) <> "" Then strSelQry &= " And POHdr.LRID " & IIf(InStr(Trim(LCase(arrParamInfo(93))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(93)) & ")")
        If Trim(arrParamInfo(94)) <> "" Then strSelQry &= " And POHdr.QPAID " & IIf(InStr(Trim(LCase(arrParamInfo(94))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(94)) & ")")

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        If Trim(arrParamInfo(95)) <> "" Then strSelQry &= " And POHdr.SeasonID  " & IIf(InStr(Trim(LCase(arrParamInfo(95))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(95)) & ")")
        If Trim(arrParamInfo(96)) <> "" Then strSelQry &= " And POHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamInfo(96))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(96)) & ")")
        If Trim(arrParamInfo(97)) <> "" Then strSelQry &= " And POHdr.PriceTermID " & IIf(InStr(Trim(LCase(arrParamInfo(97))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(97)) & ")")
        If Trim(arrParamInfo(98)) <> "" Then strSelQry &= " And POHdr.PaymentID " & IIf(InStr(Trim(LCase(arrParamInfo(98))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(98)) & ")")
        If Trim(arrParamInfo(99)) <> "" Then strSelQry &= " And POHdr.ShipmentTerms " & IIf(InStr(Trim(LCase(arrParamInfo(99))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(99)) & ")")

        ' Ship Via
        If Trim(arrParamInfo(100)) <> "" Then strSelQry &= " And POItemHdr.ShipModeID  " & IIf(InStr(Trim(LCase(arrParamInfo(100))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(100)) & ")")
        If Trim(arrParamInfo(101)) <> "" Then strSelQry &= " And POItemHdr.PortOfLoadingID  " & IIf(InStr(Trim(LCase(arrParamInfo(101))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(101)) & ")")
        If Trim(arrParamInfo(102)) <> "" Then strSelQry &= " And POItemHdr.PortOfDischargeID  " & IIf(InStr(Trim(LCase(arrParamInfo(102))), "null") > 0, " is null ", "in(" & Trim(arrParamInfo(102)) & ")")
        ' -- End - Selection Criteria ----------------------------


        Return strSelQry
    End Function
#End Region

#Region " Set Row Data "
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamInfo(35)) = Val(arrParamInfo(34)) Or Val(arrParamInfo(35)) = Val(arrParamInfo(33)) Then arrParamInfo(35) = 0
        If Val(arrParamInfo(34)) = Val(arrParamInfo(33)) Then arrParamInfo(34) = 0
        ' ------------------------------------------------------------------

        ' -- Shift None Value ----------------------------------------------
        strXValueIdx(2) = Val(arrParamInfo(35))     ' 14
        strXValueIdx(1) = Val(arrParamInfo(34))     ' 13
        strXValueIdx(0) = Val(arrParamInfo(33))     ' 12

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

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValue"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValue"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValue"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        ' ------------------------------------------------------------------
        Return strSRJoinON
    End Function
    Private Function GetXValue(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValue, strXValueCaption, strXValJoinON As String
        Dim i As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValue = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValue = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID "

            Case 2              ' Customer Department
                strXValueCaption = "Customer Department"
                strXValue = "ISNULL(fk" & i & "2.MainDescr,'[Department not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoDepartment fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.DeptID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.DeptID "

            Case 3              ' Buyer
                strXValueCaption = "Buyer"
                If intRowIdx1 <> 1 And intRowIdx2 <> 1 Then strXValue &= "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') +' - '+ "
                strXValue &= "ISNULL(fk" & i & "1.DisplayName,'[Buyer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.BuyerID "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValue = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID "

            Case 12             ' Vendor Contact
                strXValueCaption = "Vendor Contact"
                If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValue &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValue &= "ISNULL(fk" & i & "1.DisplayName,'[Vendor Contact not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.MerchID "

            Case 21             ' Team
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01"))
                strXValue = "ISNULL(fk" & i & "0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID "

            Case 22             ' Team Coordinator
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValue = "ISNULL(fk" & i & "1.UserName,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID " & _
                    " Left Join UserMaster fk" & i & "1 on fk" & i & "1.pUserID = fk" & i & "0.CoUserID "

            Case 23             ' M R
                strXValueCaption = "M R"
                strXValue = "ISNULL(fk" & i & "0.UserName,'[MR not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.MRTeam "

            Case 24             ' Q R
                strXValueCaption = "Q R"
                strXValue = "ISNULL(fk" & i & "0.UserName,'[QR not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.QRID "

            Case 25             ' L R
                strXValueCaption = "L R"
                strXValue = "ISNULL(fk" & i & "0.UserName,'[LR not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.LRID "

            Case 26             ' Q P A
                strXValueCaption = "Q P A"
                strXValue = "ISNULL(fk" & i & "0.UserName,'[QPA not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.QPAID "

            Case 31             ' Season
                strXValueCaption = "Season"
                strXValue = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.SeasonID "

            Case 32             ' Price Term
                strXValueCaption = "Price Terms"
                strXValue = "ISNULL(fk" & i & "0.MainDescr,'[Price Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.PriceTermID "

            Case 33             ' Payment Term
                strXValueCaption = "Payment Terms"
                strXValue = "ISNULL(fk" & i & "0.MainDescr,'[Payment Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.PaymentID "

            Case 34             ' Shipment Terms
                strXValueCaption = "Shipment Terms"
                strXValue = "ISNULL(fk" & i & "0.MainDescr,'[Shipment Terms Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.ShipmentTerms "

            Case 36           ' Product Category
                strXValueCaption = "Product Category"
                strXValue = "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 37           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                If intRowIdx1 <> 36 And intRowIdx2 <> 36 Then strXValue &= "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified] +' - '+ "
                strXValue &= "ISNULL(fk" & i & "2.MainDescr,'[Product Sub-Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 38           ' Product
                strXValueCaption = "Product"
                strXValue = "ISNULL(fk" & i & "1.MainDescr,'[Product not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID "

            Case 41           ' Ship Via
                strXValueCaption = "Ship Via"
                strXValue = "ISNULL(fk" & i & "0.MainDescr,'[Ship Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.ShipModeID "

            Case 42           ' Port of Loading
                strXValueCaption = "Port of Loading"
                strXValue = "ISNULL(fk" & i & "0.MainDescr,'[Port of Loading not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.PortofLoadingID "

            Case 43           ' Port of Discharge
                strXValueCaption = "Port of Discharge"
                strXValue = "ISNULL(fk" & i & "0.MainDescr,'[Port of Discharge Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.PortOfDischargeID "

            Case 51           ' Base Material Category
                strXValueCaption = "Material Category"
                strXValue = "ISNULL(fk" & i & "1.CategoryDs,'[Material Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " left join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 52           ' Base Material
                strXValueCaption = "Base Material"
                strXValue = "ISNULL(fk" & i & "1.ItemDescr,'[Base Material not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " left join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 53           ' Production Route
                strXValueCaption = "Production Route"
                strXValue = "ISNULL(fk" & i & "1.ProdRoute,'[Production Route not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " left join TnAMasterRoute fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.TnAID "

            Case 54           ' Composition
                strXValueCaption = "Composition"
                strXValue = "ISNULL(fk" & i & "1.MainDescr,'[Composition not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ComposID "

            Case 55           ' Quota Category
                strXValueCaption = "Quota Category"
                strXValue = "ISNULL(fk" & i & "1.MainDescr,'[Quota Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.QCatgID "

            Case 56           ' Order Type
                strXValueCaption = "Order Type"
                strXValue = "(Case POHdr.OrderType When 3 Then 'Promotional' When 2 Then 'Repeat' Else 'Initial' End)"

            Case 57           ' PO Level
                strXValueCaption = "PO Level"
                strXValue = "ISNULL(fk" & i & "0.MainDescr,'[PO Level not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.POLevelID "

            Case 58           ' Color Code
                strXValueCaption = "Color Code"
                strXValue = "(Case POHdr.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End)"

            Case 77           ' Cancellation Reason
                strXValueCaption = "Cancellation Reason"
                strXValue = "(Case POItemHdr.Status When 50 Then ISNULL(fk" & i & "0.MainDescr,POItemHdr.POItemCancelReasonDescr) Else ISNULL(fk" & i & "1.MainDescr,POItemHdr.POCancelReasonDescr) End)"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.POItemCancelReasonID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = POHdr.POCancelReasonID "

            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValue, "XValue")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function
#End Region

End Class
