Imports Microsoft.VisualBasic

Public Class POMIS072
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

        strYValueDivisor = "1"
        strSelCriteria(0) = "" : strSelCriteria(1) = "" : strSelCriteria(2) = "" : strSelCriteria(3) = "" : strSelCriteria(4) = ""
        ' =================== Load Variables ======================================================================
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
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

        Dim strQuery, strSql, strView As String
        ' =================== Build Base Queries ==================================================================
        strView = "" : strQuery = ""
        If Val(arrParamInfo(21)) = 50 Then          ' Cancelled POs only
            strSql = BuildQuery(50)
            strView &= IIf(Trim(strView) = "", "", " UNION ") & strSql
        End If

        If Val(arrParamInfo(21)) = 0 Or Val(arrParamInfo(21)) = 11 Then          ' Open Only or Total Business
            strSql = BuildQuery(0)
            strView &= IIf(Trim(strView) = "", "", " UNION ") & strSql
        End If

        If Val(arrParamInfo(21)) = 0 Or Val(arrParamInfo(21)) = 65 Then          ' Shipped Only or Total Business
            strSql = BuildQuery(65)
            strView &= IIf(Trim(strView) = "", "", " UNION ") & strSql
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
            " From ( " & strView & " ) tbl " & _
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
    Private Function BuildQuery(ByVal int0QryMode As Int16) As String
        Dim strQry, strYValue, strDateField, strWhere, strValue, strValue1 As String

        strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = ""

        ' -- Cell Value ----------------------------------------------------
        If Val(arrParamInfo(30)) > 5 Then       ' Qty
            strYValue = IIf(int0QryMode = 65, " ISNULL(POItemHdr.ShippedQty,0) ", " (POItemHdr.Qty-ISNULL(POItemHdr.ShippedQty,0)) ")
        Else                                    ' Value
            strYValue = IIf(int0QryMode = 65, " ISNULL(POItemHdr.ShippedValue,0) ", " ( (POItemHdr.Qty-ISNULL(POItemHdr.ShippedQty,0)) * POItemHdr.Price ) ")
        End If
        ' Apply Divisor
        strYValue = "(" & strYValue & "*" & strYValueDivisor & ")"
        ' ------------------------------------------------------------------

        ' -- Date Field ----------------------------------------------------
        If Val(arrParamInfo(24)) = 1 Then       ' Order Booking - Receipt Period
            strDateField = "ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate,POHdr.recDt))"
            strSelCriteria(1) = "Order Booking"
        Else                                    ' Shippment - Target / Actual
            strSelCriteria(1) = "Shipment Target / Actual"
            Select Case int0QryMode
                Case 50             ' Cancelled - Actual date of Cancellation or Closure
                    strDateField = "(Case When POItemHdr.recDt < POHdr.recDt Then POHdr.recDt Else POItemHdr.recDt End)"
                Case 65             ' Shipped - Actual Shipment Date
                    strDateField = "POItemHdr.ShipDt"
                Case Else           ' Open - Delivery Target Date
                    strDateField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
            End Select
        End If
        ' ------------------------------------------------------------------

        ' -- Where Clause --------------------------------------------------
        Select Case int0QryMode
            Case 50             ' Cancelled
                strWhere = " And ( Convert(int,POHdr.Status) in (50,65) Or POItemHdr.Status in (50,65) ) " & _
                    " And POItemHdr.Qty > ISNULL(POItemHdr.ShippedQty,0) "

            Case 65             ' Shipped
                strWhere = " And ( Convert(int,POHdr.Status) in (50,65) Or POItemHdr.Status in (50,65) ) " & _
                    " And ISNULL(POItemHdr.ShippedQty,0) > 0 And POItemHdr.ShipDt is not null "

            Case Else           ' Open
                strWhere = " And Convert(int,POHdr.Status) in (0,20) And POItemHdr.Status in (0,20) " & _
                    " And POItemHdr.Qty > ISNULL(POItemHdr.ShippedQty,0) "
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

        strQry &= " From POHdr " & _
            " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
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

            Case 55           ' Order Type
                strXValueCaption = "Order Type"
                strXValue = "(Case POHdr.OrderType When 3 Then 'Promotional' When 2 Then 'Repeat' Else 'Initial' End)"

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

Public Class BusinessSnapshotV2
    Private MISReportFx As MISReports
    Private ds As DataSet

    Private arrParamString(), arrMoreParamInfo(), strXCaption, strXValue, strXValueIDs, strXValueIdx, strJoinON, strValue As String

    Private dtDate, dtLDate As Date
    Private strFinYearID, strFinYearName, dtYearOpen, dtYearClose As String
    Private strLFinYearID, strLFinYearName, dtLYearOpen, dtLYearClose As String

    Private ReportQuery, strQry, strBaseQry, strTemp As String

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        Dim intLoop As Integer
        For intLoop = 81 To 119
            If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
            End If
        Next
        ' ------------------------------------------------------------

        ' ---- More Criteria -----------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)
        ' ------------------------------------------------------------

        ' ---- Set Variables -----------------------------------------
        dtDate = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtLDate = dtDate.AddYears(-1)
        ' ------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

    End Sub
    Public Sub GenerateMISReport()

        Dim colFinYr As Collection
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Get Fiscal Tear ------------------------------------------
        colFinYr = MISReportFx.CommonFxn.GetFiscalYear(MISReportFx.CommonFxn.DateCheck.DateToString(dtDate, MISReportFx.DateFormat))
        strFinYearID = colFinYr.Item(1)
        strFinYearName = colFinYr.Item(2)
        dtYearOpen = colFinYr.Item(4)
        dtYearClose = colFinYr.Item(5)
        ' ---------------------------------------------------------------

        ' ---- Get Last Fiscal Tear -------------------------------------
        colFinYr = MISReportFx.CommonFxn.GetFiscalYear(MISReportFx.CommonFxn.DateCheck.DateToString(dtLDate, MISReportFx.DateFormat))
        strLFinYearID = colFinYr.Item(1)
        strLFinYearName = colFinYr.Item(2)
        dtLYearOpen = colFinYr.Item(4)
        dtLYearClose = colFinYr.Item(5)
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        If InStr("--6--8--10--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        End If
        GenerateBussinessRevenue()
        GenerateOnTimeDeliveries()
        ' GenerateClaimsComparison()
        ' GenerateInspectionSummaries()
        ' ComplianceStatus()
        If InStr("--6--8--10--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
        End If
        ' ---------------------------------------------------------------


    End Sub

#Region " Business Revenue "
    Public Sub GenerateBussinessRevenue()
        If Val(arrParamString(61)) <> 1 Then Exit Sub

        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateBussinessRevenueQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Dim dtTemp As DataTable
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
        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Format Report ----------------------------------------------
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "Business Revenue")
            strValue = Trim(strXCaption) _
               & vbTab & "Shipped during the year<br />" & strFinYearName & "" _
               & vbTab & "Shipped during the month " & Format(dtDate, "MMM yyyy") & "" _
               & vbTab & "Shipped during the year<br />" & strLFinYearName & "" _
               & vbTab & "Shipped during the month " & Format(dtLDate, "MMM yyyy") & "" _
               & vbTab & "Growth %age for the Month" _
               & vbTab & "Growth %age for the Year"
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' align='center' valign='top'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left valign=middle class='silver GroupBorderLeft GroupBorderTop GroupBorderRight BorderBottomWhite SmallCaps questions Bold'>Business Revenue</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' align=center valign=middle class='silver GroupBorderLeft BorderTop BorderRightWhite questions Bold'>" & Trim(strXCaption) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTop BorderRightWhite questions Bold'>Shipped<br />during the year<br />" & strFinYearName & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTop BorderRightWhite questions Bold'>Shipped<br />during the year<br />" & strLFinYearName & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTop BorderRightWhite questions Bold'>Shipped<br />during the month<br />" & Format(dtDate, "MMM yyyy") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTop BorderRightWhite questions Bold'>Shipped<br />during the month<br />" & Format(dtLDate, "MMM yyyy") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTop BorderRightWhite questions Bold'>Growth %age<br />for the Month</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTop GroupBorderRight questions Bold'>Growth %age<br />for the Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If
        ' ---------------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 And InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        Dim i As Integer
        Dim dblShipYTD_CY, dblShipMTD_CY, dblShipYTD_LY, dblShipMTD_LY, dblGrowthMTD, dblGrowthYTD As Double
        Dim dblGShipYTD_CY, dblGShipMTD_CY, dblGShipYTD_LY, dblGShipMTD_LY As Double

        i = 0 : dblGShipYTD_CY = 0 : dblGShipMTD_CY = 0 : dblGShipYTD_LY = 0 : dblGShipMTD_LY = 0
        While i < dtTemp.Rows.Count

            ' ---- Get Values into Variables ------------------------------------------
            dblShipYTD_CY = dtTemp.Rows(i).Item("ShipYTDValueCY")
            dblShipMTD_CY = dtTemp.Rows(i).Item("ShipMTDValueCY")
            dblShipYTD_LY = dtTemp.Rows(i).Item("ShipYTDValueLY")
            dblShipMTD_LY = dtTemp.Rows(i).Item("ShipMTDValueLY")

            dblGShipYTD_CY += dblShipYTD_CY : dblGShipMTD_CY += dblShipMTD_CY
            dblGShipYTD_LY += dblShipYTD_LY : dblGShipMTD_LY += dblShipMTD_LY

            dblGrowthYTD = 0 : dblGrowthMTD = 0
            If dblShipYTD_CY > 0 And dblShipYTD_LY > 0 Then
                dblGrowthYTD = System.Math.Round((dblShipYTD_CY - dblShipYTD_LY) * 100 / dblShipYTD_LY, 0)
            End If
            If dblShipMTD_CY > 0 And dblShipMTD_LY > 0 Then
                dblGrowthMTD = System.Math.Round((dblShipMTD_CY - dblShipMTD_LY) * 100 / dblShipMTD_LY, 0)
            End If
            ' -------------------------------------------------------------------------

            ' ---- Print Details ------------------------------------------------------
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strValue = vbTab & vbTab & Trim(dtTemp.Rows(i).Item("GroupName1")) _
                    & vbTab & Format(dblShipYTD_CY, "##,##0.00;(##,###.00)") _
                    & vbTab & Format(dblShipYTD_LY, "##,##0.00;(##,###.00)") _
                    & vbTab & Format(dblShipMTD_CY, "##,##0.00;(##,###.00)") _
                    & vbTab & Format(dblShipMTD_LY, "##,##0.00;(##,###.00)") _
                    & vbTab & Format(dblGrowthMTD, "##,##0;(##,##0)") & "%" _
                    & vbTab & Format(dblGrowthYTD, "##,##0;(##,##0)") & "%"
                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' align='left' valign='top' class='GroupBorderLeft BorderBottom BorderRight questions'>" & Trim(dtTemp.Rows(i).Item("GroupName1")) & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom BorderRight questions'>&nbsp;" & IIf(dblShipYTD_CY > 0, Format(dblShipYTD_CY, "##,##0;(##,###)"), "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom BorderRight questions'>&nbsp;" & IIf(dblShipYTD_LY > 0, Format(dblShipYTD_LY, "##,##0;(##,###)"), "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom BorderRight questions'>&nbsp;" & IIf(dblShipMTD_CY > 0, Format(dblShipMTD_CY, "##,##0;(##,###)"), "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom BorderRight questions'>&nbsp;" & IIf(dblShipMTD_LY > 0, Format(dblShipMTD_LY, "##,##0;(##,###)"), "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom BorderRight questions'>&nbsp;" & IIf(dblGrowthMTD <> 0, Format(dblGrowthMTD, "##,##0;(##,##0)") & "%", "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom GroupBorderRight questions'>&nbsp;" & IIf(dblGrowthYTD <> 0, Format(dblGrowthYTD, "##,##0;(##,##0)") & "%", "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------

            i += 1
        End While

        ' ---- Print Summary - Grand Totals ---------------------------------------
        dblGrowthYTD = 0 : dblGrowthMTD = 0
        If dblGShipYTD_CY > 0 And dblGShipYTD_LY > 0 Then
            dblGrowthYTD = System.Math.Round((dblGShipYTD_CY - dblGShipYTD_LY) * 100 / dblGShipYTD_LY, 0)
        End If
        If dblShipMTD_CY > 0 And dblShipMTD_LY > 0 Then
            dblGrowthMTD = System.Math.Round((dblGShipMTD_CY - dblGShipMTD_LY) * 100 / dblGShipMTD_LY, 0)
        End If

        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strValue = vbTab & vbTab & "Grand Total" _
                & vbTab & Format(dblGShipYTD_CY, "##,##0.00;(##,###.00)") _
                & vbTab & Format(dblGShipYTD_LY, "##,##0.00;(##,###.00)") _
                & vbTab & Format(dblGShipMTD_CY, "##,##0.00;(##,###.00)") _
                & vbTab & Format(dblGShipMTD_LY, "##,##0.00;(##,###.00)") _
                & vbTab & Format(dblGrowthMTD, "##,##0;(##,##0)") & "%" _
                & vbTab & Format(dblGrowthYTD, "##,##0;(##,##0)") & "%"
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            MISReportFx.PutValue(MISReportFx.OpenMode, "")
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' align='left' valign='top' class='GroupBorderLeft GroupBorderBottom BorderRightWhite questions Bold'>Grand Total&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblGShipYTD_CY > 0, Format(dblGShipYTD_CY, "##,##0;(##,###)"), "") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblGShipYTD_LY > 0, Format(dblGShipYTD_LY, "##,##0;(##,###)"), "") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblGShipMTD_CY > 0, Format(dblGShipMTD_CY, "##,##0;(##,###)"), "") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblGShipMTD_LY > 0, Format(dblGShipMTD_LY, "##,##0;(##,###)"), "") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblGrowthMTD <> 0, Format(dblGrowthMTD, "##,##0;(##,##0)") & "%", "") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderBottom GroupBorderRight questions Bold'>&nbsp;" & IIf(dblGrowthYTD <> 0, Format(dblGrowthYTD, "##,##0;(##,##0)") & "%", "") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td></tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' class='FourPX'>&nbsp;</td></tr>")
        End If
        ' -------------------------------------------------------------------------
    End Sub
    Public Function GenerateBussinessRevenueQuery() As String
        Dim strSQL As String
        ' ---- Build Query ----------------------------------------------
        strSQL = " Select " & _
            " " & IIf(Trim(strXValueIDs) = "", "''", Trim(strXValueIDs)) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue) = "", "''", Trim(strXValue)) & " As GroupName1, " & _
            " ShipMTDValueCY = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (dtDate.Month + (dtDate.Year * 100)) & " Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ShipYTDValueCY = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ShipMTDValueLY = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (dtLDate.Month + (dtLDate.Year * 100)) & " Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End)," & _
            " ShipYTDValueLY = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtLYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtLYearClose & "')) Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End) " & _
            " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
            " " & strJoinON & " " & _
            " Where POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtLYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) "

        If MISReportFx.CommonFxn.User.ContactType = 1 Then          ' Customer
            strSQL &= " And POHdr.CustomerID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        ElseIf MISReportFx.CommonFxn.User.ContactType = 2 Then      ' Vendor
            strSQL &= " And POHdr.VendorID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        Else
            strSQL &= " AND ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.CommonFxn.User.ID & "'),'-1') >= 0 "
        End If

        ' ---------------------------------------------------------------

        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        If Trim(arrParamString(81)) <> "" Then strSQL &= " And POHdr.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(83)) <> "" Then strSQL &= " And POHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
        If Trim(arrParamString(84)) <> "" Then strSQL &= " And POHdr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
        If Trim(arrParamString(85)) <> "" Then strSQL &= " And POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' " & _
            "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

        ' Vendor; Vendor Contact; Vendor Country
        If Trim(arrParamString(82)) <> "" Then strSQL &= " And POHdr.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
        If Trim(arrParamString(86)) <> "" Then strSQL &= " And POHdr.MerchID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
        If Trim(arrParamString(87)) <> "" Then strSQL &= " And POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' " & _
            "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & " ) "

        ' Product Category
        If Trim(arrParamString(88)) <> "" Then strSQL &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            "   And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & " ) "

        ' Product
        If Trim(arrParamString(89)) <> "" Then strSQL &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            "   And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ") ") & " ) "

        ' Team; MR; QR; LR; QPA
        If Trim(arrParamString(90)) <> "" Then strSQL &= " And POHdr.TeamID  " & IIf(InStr(Trim(LCase(arrParamString(90))), "null") > 0, " is null ", "in(" & Trim(arrParamString(90)) & ")")
        If Trim(arrParamString(91)) <> "" Then strSQL &= " And POHdr.MRTeam " & IIf(InStr(Trim(LCase(arrParamString(91))), "null") > 0, " is null ", "in(" & Trim(arrParamString(91)) & ")")
        If Trim(arrParamString(92)) <> "" Then strSQL &= " And POHdr.QRID " & IIf(InStr(Trim(LCase(arrParamString(92))), "null") > 0, " is null ", "in(" & Trim(arrParamString(92)) & ")")
        If Trim(arrParamString(93)) <> "" Then strSQL &= " And POHdr.LRID " & IIf(InStr(Trim(LCase(arrParamString(93))), "null") > 0, " is null ", "in(" & Trim(arrParamString(93)) & ")")
        If Trim(arrParamString(94)) <> "" Then strSQL &= " And POHdr.QPAID " & IIf(InStr(Trim(LCase(arrParamString(94))), "null") > 0, " is null ", "in(" & Trim(arrParamString(94)) & ")")

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        If Trim(arrParamString(95)) <> "" Then strSQL &= " And POHdr.SeasonID  " & IIf(InStr(Trim(LCase(arrParamString(95))), "null") > 0, " is null ", "in(" & Trim(arrParamString(95)) & ")")
        If Trim(arrParamString(96)) <> "" Then strSQL &= " And POHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(96))), "null") > 0, " is null ", "in(" & Trim(arrParamString(96)) & ")")
        If Trim(arrParamString(97)) <> "" Then strSQL &= " And POHdr.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(97))), "null") > 0, " is null ", "in(" & Trim(arrParamString(97)) & ")")
        If Trim(arrParamString(98)) <> "" Then strSQL &= " And POHdr.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(98))), "null") > 0, " is null ", "in(" & Trim(arrParamString(98)) & ")")
        If Trim(arrParamString(99)) <> "" Then strSQL &= " And POHdr.ShipmentTerms " & IIf(InStr(Trim(LCase(arrParamString(99))), "null") > 0, " is null ", "in(" & Trim(arrParamString(99)) & ")")

        ' Ship Via
        If Trim(arrParamString(100)) <> "" Then strSQL &= " And POItemHdr.ShipModeID  " & IIf(InStr(Trim(LCase(arrParamString(100))), "null") > 0, " is null ", "in(" & Trim(arrParamString(100)) & ")")
        If Trim(arrParamString(101)) <> "" Then strSQL &= " And POItemHdr.PortOfLoadingID  " & IIf(InStr(Trim(LCase(arrParamString(101))), "null") > 0, " is null ", "in(" & Trim(arrParamString(101)) & ")")
        If Trim(arrParamString(102)) <> "" Then strSQL &= " And POItemHdr.PortOfDischargeID  " & IIf(InStr(Trim(LCase(arrParamString(102))), "null") > 0, " is null ", "in(" & Trim(arrParamString(102)) & ")")
        ' -- End - Selection Criteria ----------------------------

        ' -- Group by --------------------------------------------
        strValue = ""
        If Trim(strXValueIDs) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs)
        If Trim(strXValue) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue)
        If Trim(strValue) <> "" Then strSQL &= " Group by " & strValue & " "
        ' -- End - Group by --------------------------------------

        strSQL &= " Order by GroupName1 "
        ' ---------------------------------------------------------------
        Return strSQL
    End Function
#End Region

#Region " On-time Deliveries "
    Public Sub GenerateOnTimeDeliveries()
        If Val(arrParamString(61)) <> 1 Then Exit Sub

        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateOnTimeDeliveriesQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Dim dtTemp As DataTable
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
        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Format Report ----------------------------------------------
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "On-Time Deliveries")
            strValue = Trim(strXCaption) _
               & vbTab & "Shipped during the year<br />" & strFinYearName & "" _
               & vbTab & "Shipped during the month " & Format(dtDate, "MMM yyyy") & "" _
               & vbTab & "Shipped during the year<br />" & strLFinYearName & "" _
               & vbTab & "Shipped during the month " & Format(dtLDate, "MMM yyyy") & ""
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' align='center' valign='top'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left valign=middle class='silver GroupBorderLeft GroupBorderTop GroupBorderRight BorderBottomWhite SmallCaps questions Bold'>On-Time Deliveries</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='60%' align=center valign=middle class='silver GroupBorderLeft BorderTop BorderRightWhite questions Bold'>" & Trim(strXCaption) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTop BorderRightWhite questions Bold'>Shipped<br />during the year<br />" & strFinYearName & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTop BorderRightWhite questions Bold'>Shipped<br />during the year<br />" & strLFinYearName & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTop BorderRightWhite questions Bold'>Shipped<br />during the month<br />" & Format(dtDate, "MMM yyyy") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTop GroupBorderRight questions Bold'>Shipped<br />during the month<br />" & Format(dtLDate, "MMM yyyy") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If
        ' ---------------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 And InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        Dim i As Integer
        Dim dblShipYTD_CY, dblShipMTD_CY, dblShipYTD_LY, dblShipMTD_LY, dblShipYTD_CY_OT, dblShipMTD_CY_OT, dblShipYTD_LY_OT, dblShipMTD_LY_OT As Double
        Dim dblGShipYTD_CY, dblGShipMTD_CY, dblGShipYTD_LY, dblGShipMTD_LY, dblGShipYTD_CY_OT, dblGShipMTD_CY_OT, dblGShipYTD_LY_OT, dblGShipMTD_LY_OT As Double
        Dim dblPageYTD_CY_OT, dblPageMTD_CY_OT, dblPageYTD_LY_OT, dblPageMTD_LY_OT As Double

        i = 0 : dblGShipYTD_CY = 0 : dblGShipMTD_CY = 0 : dblGShipYTD_LY = 0 : dblGShipMTD_LY = 0
        While i < dtTemp.Rows.Count

            ' ---- Get Values into Variables ------------------------------------------
            dblShipYTD_CY = dtTemp.Rows(i).Item("ShipYTDValueCY")
            dblShipMTD_CY = dtTemp.Rows(i).Item("ShipMTDValueCY")
            dblShipYTD_LY = dtTemp.Rows(i).Item("ShipYTDValueLY")
            dblShipMTD_LY = dtTemp.Rows(i).Item("ShipMTDValueLY")

            dblShipYTD_CY_OT = dtTemp.Rows(i).Item("OTShipYTDValueCY")
            dblShipMTD_CY_OT = dtTemp.Rows(i).Item("OTShipMTDValueCY")
            dblShipYTD_LY_OT = dtTemp.Rows(i).Item("OTShipYTDValueLY")
            dblShipMTD_LY_OT = dtTemp.Rows(i).Item("OTShipMTDValueLY")

            dblGShipYTD_CY += dblShipYTD_CY : dblGShipMTD_CY += dblShipMTD_CY
            dblGShipYTD_LY += dblShipYTD_LY : dblGShipMTD_LY += dblShipMTD_LY

            dblGShipYTD_CY_OT += dblShipYTD_CY_OT : dblGShipMTD_CY_OT += dblShipMTD_CY_OT
            dblGShipYTD_LY_OT += dblShipYTD_LY_OT : dblGShipMTD_LY_OT += dblShipMTD_LY_OT

            dblPageYTD_CY_OT = 0 : dblPageMTD_CY_OT = 0 : dblPageYTD_LY_OT = 0 : dblPageMTD_LY_OT = 0
            If dblShipYTD_CY > 0 And dblShipYTD_CY_OT > 0 Then
                dblPageYTD_CY_OT = System.Math.Round(dblShipYTD_CY_OT * 100 / dblShipYTD_CY, 0)
            End If
            If dblShipMTD_CY > 0 And dblShipMTD_CY_OT > 0 Then
                dblPageMTD_CY_OT = System.Math.Round(dblShipMTD_CY_OT * 100 / dblShipMTD_CY, 0)
            End If
            If dblShipYTD_LY > 0 And dblShipYTD_LY_OT > 0 Then
                dblPageYTD_LY_OT = System.Math.Round(dblShipYTD_LY_OT * 100 / dblShipYTD_LY, 0)
            End If
            If dblShipMTD_LY > 0 And dblShipMTD_LY_OT > 0 Then
                dblPageMTD_LY_OT = System.Math.Round(dblShipMTD_LY_OT * 100 / dblShipMTD_LY, 0)
            End If
            ' -------------------------------------------------------------------------

            ' ---- Print Details ------------------------------------------------------
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strValue = vbTab & vbTab & Trim(dtTemp.Rows(i).Item("GroupName1")) _
                    & vbTab & Format(dblPageYTD_CY_OT, "##,##0.00;(##,###.00)") & "%" _
                    & vbTab & Format(dblPageYTD_LY_OT, "##,##0.00;(##,###.00)") & "%" _
                    & vbTab & Format(dblPageMTD_CY_OT, "##,##0.00;(##,###.00)") & "%" _
                    & vbTab & Format(dblPageMTD_LY_OT, "##,##0.00;(##,###.00)") & "%"
                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='60%' align='left' valign='top' class='GroupBorderLeft BorderBottom BorderRight questions'>" & Trim(dtTemp.Rows(i).Item("GroupName1")) & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom BorderRight questions'>&nbsp;" & IIf(dblPageYTD_CY_OT > 0, Format(dblPageYTD_CY_OT, "##,##0;(##,###)") & "%", "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom BorderRight questions'>&nbsp;" & IIf(dblPageYTD_LY_OT > 0, Format(dblPageYTD_LY_OT, "##,##0;(##,###)") & "%", "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom BorderRight questions'>&nbsp;" & IIf(dblPageMTD_CY_OT > 0, Format(dblPageMTD_CY_OT, "##,##0;(##,###)") & "%", "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom GroupBorderRight questions'>&nbsp;" & IIf(dblPageMTD_LY_OT > 0, Format(dblPageMTD_LY_OT, "##,##0;(##,###)") & "%", "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------

            i += 1
        End While

        ' ---- Print Summary - Grand Totals ---------------------------------------
        dblPageYTD_CY_OT = 0 : dblPageMTD_CY_OT = 0 : dblPageYTD_LY_OT = 0 : dblPageMTD_LY_OT = 0
        If dblGShipYTD_CY > 0 And dblGShipYTD_CY_OT > 0 Then
            dblPageYTD_CY_OT = System.Math.Round(dblGShipYTD_CY_OT * 100 / dblGShipYTD_CY, 0)
        End If
        If dblGShipMTD_CY > 0 And dblGShipMTD_CY_OT > 0 Then
            dblPageMTD_CY_OT = System.Math.Round(dblGShipMTD_CY_OT * 100 / dblGShipMTD_CY, 0)
        End If
        If dblGShipYTD_LY > 0 And dblGShipYTD_LY_OT > 0 Then
            dblPageYTD_LY_OT = System.Math.Round(dblGShipYTD_LY_OT * 100 / dblGShipYTD_LY, 0)
        End If
        If dblGShipMTD_LY > 0 And dblGShipMTD_LY_OT > 0 Then
            dblPageMTD_LY_OT = System.Math.Round(dblGShipMTD_LY_OT * 100 / dblGShipMTD_LY, 0)
        End If

        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strValue = vbTab & vbTab & "Grand Total" _
                & vbTab & Format(dblPageYTD_CY_OT, "##,##0.00;(##,###.00)") & "%" _
                & vbTab & Format(dblPageYTD_LY_OT, "##,##0.00;(##,###.00)") & "%" _
                & vbTab & Format(dblPageMTD_CY_OT, "##,##0.00;(##,###.00)") & "%" _
                & vbTab & Format(dblPageMTD_LY_OT, "##,##0.00;(##,###.00)") & "%"
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            MISReportFx.PutValue(MISReportFx.OpenMode, "")
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='60%' align='left' valign='top' class='GroupBorderLeft GroupBorderBottom BorderRightWhite questions Bold'>Grand Total&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblPageYTD_CY_OT > 0, Format(dblPageYTD_CY_OT, "##,##0;(##,###)") & "%", "") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblPageYTD_LY_OT > 0, Format(dblPageYTD_LY_OT, "##,##0;(##,###)") & "%", "") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblPageMTD_CY_OT > 0, Format(dblPageMTD_CY_OT, "##,##0;(##,###)") & "%", "") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderBottom GroupBorderRight questions Bold'>&nbsp;" & IIf(dblPageMTD_LY_OT > 0, Format(dblPageMTD_LY_OT, "##,##0;(##,###)") & "%", "") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td></tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' class='FourPX'>&nbsp;</td></tr>")
        End If
        ' -------------------------------------------------------------------------
    End Sub
    Public Function GenerateOnTimeDeliveriesQuery() As String
        Dim strSQL As String
        ' ---- Build Query ----------------------------------------------
        strSQL = " Select " & _
            " " & IIf(Trim(strXValueIDs) = "", "''", Trim(strXValueIDs)) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue) = "", "''", Trim(strXValue)) & " As GroupName1, " & _
            " ShipMTDValueCY = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (dtDate.Month + (dtDate.Year * 100)) & " Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ShipYTDValueCY = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ShipMTDValueLY = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (dtLDate.Month + (dtLDate.Year * 100)) & " Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End)," & _
            " ShipYTDValueLY = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtLYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtLYearClose & "')) Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " OTShipMTDValueCY = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (dtDate.Month + (dtDate.Year * 100)) & " And ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ExtendedDt,POMIS.Dt)) >= POMIS.Dt Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " OTShipYTDValueCY = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) And ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ExtendedDt,POMIS.Dt)) >= POMIS.Dt Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " OTShipMTDValueLY = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (dtLDate.Month + (dtLDate.Year * 100)) & " And ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ExtendedDt,POMIS.Dt)) >= POMIS.Dt Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End)," & _
            " OTShipYTDValueLY = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtLYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtLYearClose & "')) And ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ExtendedDt,POMIS.Dt)) >= POMIS.Dt Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End) " & _
            " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
            " " & strJoinON & " " & _
            " Where POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtLYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) "

        If MISReportFx.CommonFxn.User.ContactType = 1 Then          ' Customer
            strSQL &= " And POHdr.CustomerID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        ElseIf MISReportFx.CommonFxn.User.ContactType = 2 Then      ' Vendor
            strSQL &= " And POHdr.VendorID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        Else
            strSQL &= " AND ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.CommonFxn.User.ID & "'),'-1') >= 0 "
        End If

        ' ---------------------------------------------------------------

        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        If Trim(arrParamString(81)) <> "" Then strSQL &= " And POHdr.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(83)) <> "" Then strSQL &= " And POHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
        If Trim(arrParamString(84)) <> "" Then strSQL &= " And POHdr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
        If Trim(arrParamString(85)) <> "" Then strSQL &= " And POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' " & _
            "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

        ' Vendor; Vendor Contact; Vendor Country
        If Trim(arrParamString(82)) <> "" Then strSQL &= " And POHdr.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
        If Trim(arrParamString(86)) <> "" Then strSQL &= " And POHdr.MerchID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
        If Trim(arrParamString(87)) <> "" Then strSQL &= " And POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' " & _
            "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & " ) "

        ' Product Category
        If Trim(arrParamString(88)) <> "" Then strSQL &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            "   And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & " ) "

        ' Product
        If Trim(arrParamString(89)) <> "" Then strSQL &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            "   And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ") ") & " ) "

        ' Team; MR; QR; LR; QPA
        If Trim(arrParamString(90)) <> "" Then strSQL &= " And POHdr.TeamID  " & IIf(InStr(Trim(LCase(arrParamString(90))), "null") > 0, " is null ", "in(" & Trim(arrParamString(90)) & ")")
        If Trim(arrParamString(91)) <> "" Then strSQL &= " And POHdr.MRTeam " & IIf(InStr(Trim(LCase(arrParamString(91))), "null") > 0, " is null ", "in(" & Trim(arrParamString(91)) & ")")
        If Trim(arrParamString(92)) <> "" Then strSQL &= " And POHdr.QRID " & IIf(InStr(Trim(LCase(arrParamString(92))), "null") > 0, " is null ", "in(" & Trim(arrParamString(92)) & ")")
        If Trim(arrParamString(93)) <> "" Then strSQL &= " And POHdr.LRID " & IIf(InStr(Trim(LCase(arrParamString(93))), "null") > 0, " is null ", "in(" & Trim(arrParamString(93)) & ")")
        If Trim(arrParamString(94)) <> "" Then strSQL &= " And POHdr.QPAID " & IIf(InStr(Trim(LCase(arrParamString(94))), "null") > 0, " is null ", "in(" & Trim(arrParamString(94)) & ")")

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        If Trim(arrParamString(95)) <> "" Then strSQL &= " And POHdr.SeasonID  " & IIf(InStr(Trim(LCase(arrParamString(95))), "null") > 0, " is null ", "in(" & Trim(arrParamString(95)) & ")")
        If Trim(arrParamString(96)) <> "" Then strSQL &= " And POHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(96))), "null") > 0, " is null ", "in(" & Trim(arrParamString(96)) & ")")
        If Trim(arrParamString(97)) <> "" Then strSQL &= " And POHdr.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(97))), "null") > 0, " is null ", "in(" & Trim(arrParamString(97)) & ")")
        If Trim(arrParamString(98)) <> "" Then strSQL &= " And POHdr.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(98))), "null") > 0, " is null ", "in(" & Trim(arrParamString(98)) & ")")
        If Trim(arrParamString(99)) <> "" Then strSQL &= " And POHdr.ShipmentTerms " & IIf(InStr(Trim(LCase(arrParamString(99))), "null") > 0, " is null ", "in(" & Trim(arrParamString(99)) & ")")

        ' Ship Via
        If Trim(arrParamString(100)) <> "" Then strSQL &= " And POItemHdr.ShipModeID  " & IIf(InStr(Trim(LCase(arrParamString(100))), "null") > 0, " is null ", "in(" & Trim(arrParamString(100)) & ")")
        If Trim(arrParamString(101)) <> "" Then strSQL &= " And POItemHdr.PortOfLoadingID  " & IIf(InStr(Trim(LCase(arrParamString(101))), "null") > 0, " is null ", "in(" & Trim(arrParamString(101)) & ")")
        If Trim(arrParamString(102)) <> "" Then strSQL &= " And POItemHdr.PortOfDischargeID  " & IIf(InStr(Trim(LCase(arrParamString(102))), "null") > 0, " is null ", "in(" & Trim(arrParamString(102)) & ")")
        ' -- End - Selection Criteria ----------------------------

        ' -- Group by --------------------------------------------
        strValue = ""
        If Trim(strXValueIDs) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs)
        If Trim(strXValue) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue)
        If Trim(strValue) <> "" Then strSQL &= " Group by " & strValue & " "
        ' -- End - Group by --------------------------------------

        strSQL &= " Order by GroupName1 "
        ' ---------------------------------------------------------------
        Return strSQL
    End Function
#End Region

#Region " Claims versus Business Revenue "
    Public Sub GenerateClaimsComparison()
        If Val(arrParamString(63)) <> 1 Then Exit Sub

        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblAchive, dblActualMClosed, dblSubActualMClosed, dblActualYearClosed, dblSubActualYearClosed, _
        dblActualOpenOrder, dblSubActualOpenOrder, dblTotalBussiness, dblSubTotalBussiness, dblTargetYear, dblSubTargetYear As Double
        Dim dttemp As DataTable
        '----------------------------------------------------------

        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' nowrap>&nbsp;Claims Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Current<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>Last<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>%age<br /> Month</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>%age<br /> Yearly</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Claims Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Current<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>Last<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Month</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Yearly</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Current Year" & vbTab _
               & "Last Year" & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy")) & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy")) & vbTab _
               & "%age Month" & vbTab _
               & "%age Yearly" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If

        While i < dttemp.Rows.Count ' Customer Loop
            strGroupID1 = dttemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dttemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = strGroupName1
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If

            While i < dttemp.Rows.Count     'Department Loop
                If strGroupID1 <> dttemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dttemp.Rows(i).Item("GroupID2")

                dblActualMClosed = dttemp.Rows(i).Item("CurrentYearValue")
                dblActualYearClosed = dttemp.Rows(i).Item("LastYearValue")
                dblActualOpenOrder = dttemp.Rows(i).Item("CurrMonth")
                dblTotalBussiness = dttemp.Rows(i).Item("TotalBusinessYTD")
                dblTargetYear = dttemp.Rows(i).Item("BusinessProjection")

                dblSubActualMClosed += dblActualMClosed
                dblSubActualYearClosed += dblActualYearClosed
                dblSubActualOpenOrder += dblActualOpenOrder
                dblSubTotalBussiness += dblTotalBussiness
                dblSubTargetYear += dblTargetYear


                If dttemp.Rows(i).Item("TotalBusinessYTD") > 0 And dttemp.Rows(i).Item("BusinessProjection") <> 0 Then
                    dblAchive = System.Math.Round((dttemp.Rows(i).Item("BusinessProjection") * 100) / dttemp.Rows(i).Item("TotalBusinessYTD"), 2)
                Else
                    dblAchive = 0
                End If
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dttemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblAchive = 0, " ", Format(dblAchive, "##,##0;(##,##0)"))
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
                i += 1
            End While      ' Department Loop
            If Trim(strGroupID2) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeftSilver BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeft BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, " ", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, " ", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, " ", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & vbTab _
                           & ""
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            dblActualMClosed = 0 : dblActualYearClosed = 0 : dblActualOpenOrder = 0 : dblTotalBussiness = 0 : dblTargetYear = 0
        End While       ' Customer Loop

        If MISReportFx.OpenMode = 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If
    End Sub
#End Region

#Region " Inspection Summaries "
    Public Sub GenerateInspectionSummaries()
        If Val(arrParamString(64)) <> 1 Then Exit Sub

        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblPassInspection, dblSubPassInspection, dblFailInspection, dblSubFailInspection, _
        dblAbortedInspection, dblSubAbortedInspection, dblTotalInspection, dblSubTotalInspection, dblGTotalInspection As Double
        Dim dttemp As DataTable
        '----------------------------------------------------------

        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' valign='bottom' align='left' nowrap>&nbsp;Inspection Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Pass</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Fail</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Aborted</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Total Inspection</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Inspection Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr  bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Pass</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Fail</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Aborted</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Total Inspection</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Pass" & vbTab _
               & "Fail" & vbTab _
               & "Aborted" & vbTab _
               & "Total Inspection" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If

        While i < dttemp.Rows.Count ' Customer Loop
            strGroupID1 = dttemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dttemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = strGroupName1
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If


            While i < dttemp.Rows.Count     'Department Loop
                If strGroupID1 <> dttemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dttemp.Rows(i).Item("GroupID2")

                dblPassInspection = dttemp.Rows(i).Item("PassInspection")
                dblFailInspection = dttemp.Rows(i).Item("FailInspection")
                dblAbortedInspection = dttemp.Rows(i).Item("AbortedInspection")
                dblTotalInspection = (dttemp.Rows(i).Item("PassInspection") + dttemp.Rows(i).Item("FailInspection") + dttemp.Rows(i).Item("AbortedInspection"))

                dblSubPassInspection += dblPassInspection
                dblSubFailInspection += dblFailInspection
                dblSubAbortedInspection += dblAbortedInspection
                dblSubTotalInspection += dblTotalInspection


                dblGTotalInspection += dblTotalInspection

                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblTotalInspection = 0, " ", dblTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblTotalInspection = 0, " ", dblTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dttemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), " ") & vbTab _
                           & IIf(dblTotalInspection = 0, " ", dblTotalInspection)
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
                i += 1
                dblTotalInspection = 0
            End While      ' Department Loop

            If Trim(strGroupID2) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubPassInspection = 0, "&nbsp;", dblSubPassInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottomSilver Font11px Bold'>" & IIf(dblSubFailInspection = 0, "&nbsp;", dblSubFailInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubAbortedInspection = 0, "&nbsp;", dblSubAbortedInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubTotalInspection = 0, "&nbsp;", dblSubTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubPassInspection = 0, "&nbsp;", dblSubPassInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottom Font11px Bold'>" & IIf(dblSubFailInspection = 0, "&nbsp;", dblSubFailInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubAbortedInspection = 0, "&nbsp;", dblSubAbortedInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubTotalInspection = 0, "&nbsp;", dblSubTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(dblSubPassInspection = 0, " ", dblSubPassInspection) & vbTab _
                           & IIf(dblSubFailInspection = 0, " ", dblSubFailInspection) & vbTab _
                           & IIf(dblSubAbortedInspection = 0, " ", dblSubAbortedInspection) & vbTab _
                           & IIf(dblSubTotalInspection = 0, " ", dblSubTotalInspection) & vbTab
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            dblSubTotalInspection = 0 : dblPassInspection = 0 : dblSubPassInspection = 0 : dblFailInspection = 0 : dblSubFailInspection = 0 : dblAbortedInspection = 0 : dblSubAbortedInspection = 0 : dblTotalInspection = 0 : dblSubTotalInspection = 0
        End While       ' Customer Loop

        If MISReportFx.OpenMode = 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='5' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='5'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='5' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='5'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If

    End Sub
#End Region

#Region " Compliance Status "
    Private Sub ComplianceStatus()
        If Val(arrParamString(65)) <> 1 Then Exit Sub


        If arrParamString(33) = "11" Then
            If Trim(arrParamString(81)) = "" Then Exit Sub
            strQry = " Select POHdr.CustomerID As GroupID2, ISNULL(fk10.DisplayName,'') As GroupName2, " & _
                " ISNULL(POHdr.VendorID, '') As GroupID1, ISNULL(fk20.DisplayName, '') As GroupName1 " & _
                " From POMISSummary POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
                " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
                " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
                "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
                " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )" & _
                " And PoHdr.CustomerID = " & Trim(arrParamString(81)) & " " & _
                " Group by POHdr.VendorID, fk20.DisplayName, POHdr.CustomerID , fk10.DisplayName"
        ElseIf arrParamString(33) = "1" Then
            If Trim(arrParamString(82)) = "" Then Exit Sub
            strQry = " Select POHdr.CustomerID As GroupID2, ISNULL(fk10.DisplayName,'') As GroupName2, " & _
                " ISNULL(POHdr.VendorID, '') As GroupID1,  ISNULL(fk20.DisplayName, '') As GroupName1 " & _
                " From POMISSummary POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
                " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
                " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
                "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
                " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )" & _
                " And PoHdr.VendorID = " & Trim(arrParamString(82)) & " " & _
                " Group by POHdr.CustomerID , fk10.DisplayName, POHdr.VendorID, fk20.DisplayName"
        Else

        End If
        ds = MISReportFx.CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Exit Sub

        If Val(arrParamString(65)) = 1 Then GenerateComplianceStatusHeader(ds.Tables(0))

    End Sub
    Public Sub GenerateComplianceStatusHeader(ByVal dtTemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupName2, strGroupID2 As String
        Dim dtTempNew As DataTable
        '----------------------------------------------------------
        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' valign='bottom' align='left' nowrap>&nbsp;Compliance</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Activity</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Color</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Pass / Fail</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Re-Audit</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Compliance</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr  bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Activity</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Color</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Pass / Fail</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Re-Audit</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Activity" & vbTab _
                  & "Color" & vbTab _
                  & "Pass / Fail" & vbTab _
                  & "Re-Audit" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If
        strGroupID1 = dtTemp.Rows(0).Item("GroupID1")
        strGroupName1 = Trim(dtTemp.Rows(0).Item("GroupName1"))

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = strGroupName1
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If


        While i < dtTemp.Rows.Count ' Customer Loop
            strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
            strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
            If strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
            dtTempNew = GenerateComplianceStatusDetails(strGroupID2, strGroupID1)
            If dtTempNew.Rows.Count > 0 Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & MISReportFx.CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), MISReportFx.DateFormat) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & MISReportFx.CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), MISReportFx.DateFormat) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dtTemp.Rows(i).Item("GroupName2")) & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), " ") & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), " ") & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), " ") & vbTab _
                       & MISReportFx.CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), MISReportFx.DateFormat)
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            i += 1
        End While       ' Customer Loop

        If MISReportFx.OpenMode = 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='6' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='6' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='6'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If
    End Sub
    Private Function GenerateComplianceStatusDetails(ByVal strCustomerID As String, ByVal strVendorID As String) As DataTable
        Dim strView As String

        strView = " Select aComp.AssoID As CustomerID, aComp.pRowID As CustomerComplianceRowID, " & _
            " aComp.ComplianceRowID  As ComplianceID, mComp.Descr As ComplianceDescr, ISNULL(cGrade.pRowID,'') As ComplianceGradeID, " & _
            " ISNULL(cGrade.CriteriaDescr,'') As GradeDescr, ISNULL(cGrade.Color,'white') As GradeColor, " & _
            " ISNULL(cGrade.SignDescr,'<') As SignDescr, ISNULL(cGrade.Marks,100) As MarksRequired, " & _
            " ISNULL(vComp.VendorID,'') As VendorID, ISNULL(vComp.pRowID,'') As VendorComplianceRowID, " & _
            " ISNULL(vComp.ComplianceCriteriaID,'') As VendorGradeID, ISNULL(vComp.MarksObtained,0) As MarksObtained, " & _
            " Pass = Case ISNULL(cGrade.SignDescr,'<') " & _
            " 	    When '<' Then (Case When ISNULL(vComp.MarksObtained,0) >= ISNULL(cGrade.Marks,100) Then 'Pass' Else 'Fail' End) " & _
            " 	    Else (Case When ISNULL(vComp.pRowID,'') <> '' Then 'Pass' Else 'Fail' End) " & _
            "             End, vComp.ReauditDate As  ReauditDate " & _
            " From AssoCustomerCompliance aComp " & _
            " Inner Join ComplianceHeader mComp on mComp.pRowID = aComp.ComplianceRowID " & _
            " Left Join ComplianceCriteria cGrade on cGrade.pRowID = aComp.ComplianceRateID " & _
            " Left Join AssoComplianceHeader vComp on vComp.ComplianceID = aComp.ComplianceRowID " & _
            "       " & IIf(Trim(strVendorID) = "", "", " And vComp.VendorID = '" & Trim(strVendorID) & "' ") & " " & _
            " 	    And vComp.pRowID in (Select Top 1 c1.pRowID From AssoComplianceHeader c1 " & _
            " 	                            Where c1.VendorID = vComp.VendorID And c1.ComplianceID = vComp.ComplianceID And c1.Status=1 " & _
            " 	                            Order by c1.AuditDate Desc) "

        strQry = " Select tbl.ComplianceDescr, Grade = ISNULL(tbl.GradeDescr,'') +' ('+ ISNULL(tbl.SignDescr,'') + lTrim(rTrim(ISNULL(tbl.MarksRequired,0))) +')', " & _
            " ISNULL(tbl.VendorComplianceRowID,'') As VendorComplianceRowID, tbl.MarksObtained, tbl.Pass, " & _
            " GradeObtained = (Case tbl.VendorGradeID  When '' Then '' Else ISNULL(vGrade.CriteriaDescr,'') +' ('+ ISNULL(vGrade.SignDescr,'') + lTrim(rTrim(ISNULL(vGrade.Marks,0))) +')' End), " & _
            " Tbl.ReauditDate " & _
            " From (" & strView & ") tbl " & _
            " Left Join ComplianceCriteria vGrade on vGrade.pRowID = tbl.VendorGradeID " & _
            " Left Join AssoHeader  Vend on Vend.pRowID = tbl.VendorID " & _
            " Left Join AssoHeader Cust on Cust.pRowID = tbl.CustomerID " & _
            " Where tbl.CustomerID = '" & Trim(strCustomerID) & "' " & _
            " Order by tbl.CustomerComplianceRowID "

        ds = MISReportFx.CommonFxn.GetData(strQry)
        GenerateComplianceStatusDetails = ds.Tables(0)
    End Function
#End Region

#Region " Old Code "
    Public Sub GenerateMISReportV1()

        Dim strQry As String
        Dim strAssoIDstring As String

        strQry = "" : ReportQuery = "" : strAssoIDstring = ""
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = " Select POHdr.CustomerID As GroupID" & IIf(arrParamString(33) = "1", "1", "2") & " , ISNULL(fk10.DisplayName,'') As GroupName" & IIf(arrParamString(33) = "1", "1", "2") & ", " & _
            " ISNULL(POHdr.VendorID, '') As GroupID" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " ISNULL(fk20.DisplayName, '') As GroupName" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " ClosedMTDValue = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ClosedYTDValue = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
            " OpenOrderValue = SUM(Case When POMIS.Status = 0 Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), SUM(ISNULL(AssoProj.BusinessProjection,0)) As BusinessProjection " & _
            " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
            " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
            " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
            " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
            "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
            " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )"

        If MISReportFx.CommonFxn.User.ContactType = 1 Then          ' Customer
            strQry &= " And POHdr.CustomerID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        ElseIf MISReportFx.CommonFxn.User.ContactType = 2 Then      ' Vendor
            strQry &= " And POHdr.VendorID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        Else
            strQry &= " AND ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.CommonFxn.User.ID & "'),'-1') >= 0 "
        End If

        If Trim(arrParamString(81)) <> "" Then strQry &= " And POHdr.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strQry &= " And POHdr.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")

        If Trim(arrParamString(33)) = "1" Then
            strQry &= "Group by POHdr.CustomerID, ISNULL(fk10.DisplayName,''), ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, '')"
        Else
            strQry &= "Group by ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, ''), POHdr.CustomerID, ISNULL(fk10.DisplayName,'') "
        End If

        ' '' -----------------------------------------------------------------
        strQry &= "            " & Chr(253) & "            " & _
            " Select POHdr.CustomerID As GroupID" & IIf(arrParamString(33) = "1", "1", "2") & " , ISNULL(fk10.DisplayName,'') As GroupName" & IIf(arrParamString(33) = "1", "1", "2") & ", " & _
            " ISNULL(POHdr.VendorID, '') As GroupID" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " ISNULL(fk20.DisplayName, '') As GroupName" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " ClosedMTDValue = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ClosedYTDValue = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
            " OpenOrderValue = SUM(Case When POMIS.Status = 0 Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), SUM(ISNULL(AssoProj.BusinessProjection,0)) As BusinessProjection " & _
            " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
            " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
            " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
            " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
            "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
            " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )"

        If MISReportFx.CommonFxn.User.ContactType = 1 Then          ' Customer
            strQry &= " And POHdr.CustomerID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        ElseIf MISReportFx.CommonFxn.User.ContactType = 2 Then      ' Vendor
            strQry &= " And POHdr.VendorID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        Else
            strQry &= " AND ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.CommonFxn.User.ID & "'),'-1') >= 0 "
        End If

        If Trim(arrParamString(81)) <> "" Then strQry &= " And POHdr.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strQry &= " And POHdr.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")

        If Trim(arrParamString(33)) = "1" Then
            strQry &= "Group by POHdr.CustomerID, ISNULL(fk10.DisplayName,''), ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, '')"
        Else
            strQry &= "Group by ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, ''), POHdr.CustomerID, ISNULL(fk10.DisplayName,'') "
        End If

        ' '' -----------------------------------------------------------------
        strQry &= "            " & Chr(253) & "            " & _
             " Select tbl.CustomerID As GroupID" & IIf(arrParamString(33) = "1", "1", "2") & " , tbl.CustomerName As GroupName" & IIf(arrParamString(33) = "1", "1", "2") & ", tbl.VendorID As GroupID" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
             " tbl.VendorName As GroupName" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
             " ISNULL(tbl.DepartmentID,'') As GroupID3, ISNULL(tbl.DeptName, '') As GroupName3,  " & _
             " SUM(tbl.CurrentYearValue) As CurrentYearValue, " & _
             " SUM(tbl.LastYearValue) As LastYearValue, SUM(tbl.CurrMonth) As CurrMonth, 0 As TotalBusinessYTD, " & _
             " ISNULL(AssoProj.BusinessProjection,0) As BusinessProjection  " & _
             " From ( Select ClaimHdr.CustomerID, Cust.DisplayName As CustomerName, ClaimHdr.VendorID, Vend.DisplayName As VendorName, ClaimHdr.DepartmentID, ISNULL(GenDept.MainDescr,'') As DeptName, ClaimHdr.ClaimDt, " & _
             " CurrentYearValue = (Case When ClaimHdr.ClaimDt is not null And (Month(ClaimHdr.ClaimDt) + (Year(ClaimHdr.ClaimDt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then ClaimHdr.ClaimAmt * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
             " LastYearValue = (Case When ClaimHdr.ClaimDt is not null And ClaimHdr.ClaimDt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then ClaimHdr.ClaimAmt * ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
             " CurrMonth = (Case When ClaimHdr.ClaimAmt = 0 Then 0 Else ClaimHdr.ClaimAmt * ISNULL(gdCurr.ConvUS,1) End), 0 as ArchievePage " & _
             " From ClaimHdr " & _
             " Inner Join AssoHeader Cust On Cust.pRowID = ClaimHdr.CustomerID " & _
             " Inner Join AssoHeader Vend On Vend.pRowID = ClaimHdr.VendorID " & _
             " Left Join AssoDepartment aDept On aDept.pRowID = ClaimHdr.DepartmentID " & _
             " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
             " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(ClaimHdr.Currency,'') " & _
             " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
             " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
             " Left Join ClaimInv On claimInv.ClaimHdrID = ClaimHdr.pRowID  " & _
             " Left Join ClaimPODtl On ClaimPODtl.ClaimHdrID = ClaimHdr.pRowID  "

        If MISReportFx.CommonFxn.User.ContactType = 1 Then          ' Customer
            strQry &= " And Hdr.CustomerID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        ElseIf MISReportFx.CommonFxn.User.ContactType = 2 Then      ' Vendor
            strQry &= " And Hdr.VendorID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        End If

        strQry &= " ) tbl " & _
            " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = tbl.CustomerID " & _
            "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(tbl.DepartmentID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' Where 1=1"

        If Trim(arrParamString(81)) <> "" Then strQry &= " And Tbl.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strQry &= " And Tbl.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
        ' If Trim(arrParamString(84)) <> "" Then strQry &= " And Tbl.DepartmentID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")

        If Trim(arrParamString(33)) = "1" Then
            strQry &= "Group by tbl.CustomerID, tbl.CustomerName, tbl.VendorID, tbl.VendorName, tbl.DepartmentID, tbl.DeptName, AssoProj.BusinessProjection  "
        Else
            strQry &= "Group by tbl.VendorID, tbl.VendorName, tbl.CustomerID, tbl.CustomerName, tbl.DepartmentID, tbl.DeptName, AssoProj.BusinessProjection "
        End If
        ' '' -----------------------------------------------------------------
        strQry &= "            " & Chr(253) & "            " & _
            " Select tbl.CustomerID As GroupID" & IIf(arrParamString(33) = "1", "1", "2") & " , tbl.CustomerName As GroupName" & IIf(arrParamString(33) = "1", "1", "2") & ", tbl.VendorID As GroupID" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " tbl.VendorName As GroupName" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " Sum(tbl.PassInspection) As PassInspection, " & _
            " Sum(tbl.FailInspection) As FailInspection, Sum(tbl.AbortedInspection) As AbortedInspection  " & _
            " From ( Select QRFeedbackhdr.CustomerID, Cust.DisplayName As CustomerName, QRFeedbackhdr.VendorID, Vend.DisplayName As VendorName, QRFeedbackhdr.InspectionDt, " & _
            " PassInspection = (Case When QRFeedbackhdr.Status in (40,45,50) Then 1 Else 0 End), " & _
            " FailInspection = (Case When QRFeedbackhdr.Status in (60,62) Then 1 Else 0 End), " & _
            " AbortedInspection = (Case When QRFeedbackhdr.Status = 20 Then 1 Else 0 End) " & _
            " From QRFeedbackhdr " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = QRFeedbackhdr.CustomerID  " & _
            " Inner Join AssoHeader Vend On Vend.pRowID = QRFeedbackhdr.VendorID  " & _
            " Where QRFeedbackhdr.Status in (20,40,45,50,60,62) "

        'If MISReportFx.CommonFxn.User.ContactType = 1 Then          ' Customer
        '    strQry &= " And QRFeedbackhdr.CustomerID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        'ElseIf MISReportFx.CommonFxn.User.ContactType = 2 Then      ' Vendor
        '    strQry &= " And QRFeedbackhdr.VendorID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        'Else
        '    strQry &= " AND ISNULL((" & POFxn.GetQRTeamMode("QRFeedbackhdr", MISReportFx.CommonFxn.User.ID) & "),'-1') >= 0 "
        'End If
        strQry &= " ) tbl Where 1=1"


        If Trim(arrParamString(81)) <> "" Then strQry &= " And Tbl.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strQry &= " And Tbl.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")

        If Trim(arrParamString(33)) = "1" Then
            strQry &= "Group by tbl.CustomerID, tbl.CustomerName, tbl.VendorID, tbl.VendorName "
        Else
            strQry &= "Group by tbl.VendorID, tbl.VendorName, tbl.CustomerID, tbl.CustomerName "
        End If
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then         ' To generate Error

            End If

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If ds.Tables(0).Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, ds.Tables(0))
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        If Val(arrParamString(61)) = 1 Then GenerateBussinessTurnOverReport(ds.Tables(0))
        If Val(arrParamString(62)) = 1 Then GenerateBussinessOnTimeDeliveryReport(ds.Tables(1))
        If Val(arrParamString(63)) = 1 Then GenerateClaimsComparisonReport(ds.Tables(2))
        If Val(arrParamString(64)) = 1 Then GenerateInspectionComparisonReport(ds.Tables(3))
        If Val(arrParamString(65)) = 1 Then ComplianceMain()
        ' ---------------------------------------------------------------

    End Sub

    Public Sub GenerateBussinessTurnOverReport(ByVal dtTemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblAchive, dblActualMClosed, dblSubActualMClosed, dblActualYearClosed, dblSubActualYearClosed, _
        dblActualOpenOrder, dblSubActualOpenOrder, dblTotalBussiness, dblSubTotalBussiness, dblTargetYear, dblSubTargetYear As Double

        '----------------------------------------------------------
        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' nowrap>&nbsp;Turn Over Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Current<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>Last<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>%age<br /> Month</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>%age<br /> Yearly</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Turn Over Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Current<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>Last<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Month</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Yearly</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Current  Year" & vbTab _
               & "Last Year" & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy")) & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy")) & vbTab _
               & "%age Month" & vbTab _
               & "%age Yearly" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If

        While i < dtTemp.Rows.Count ' Customer Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then

                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = strGroupName1
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If

            While i < dtTemp.Rows.Count     'Department Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")

                dblActualMClosed = dtTemp.Rows(i).Item("ClosedMTDValue")
                dblActualYearClosed = dtTemp.Rows(i).Item("ClosedYTDValue")
                dblActualOpenOrder = dtTemp.Rows(i).Item("OpenOrderValue")
                dblTotalBussiness = Format(dtTemp.Rows(i).Item("ClosedYTDValue") + dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)")
                dblTargetYear = dtTemp.Rows(i).Item("BusinessProjection")


                dblSubActualMClosed += dblActualMClosed
                dblSubActualYearClosed += dblActualYearClosed
                dblSubActualOpenOrder += dblActualOpenOrder
                dblSubTotalBussiness += dblTotalBussiness
                dblSubTargetYear += dblTargetYear

                If dblTotalBussiness > 0 And dtTemp.Rows(i).Item("BusinessProjection") <> 0 Then
                    dblAchive = System.Math.Round((dtTemp.Rows(i).Item("BusinessProjection") * 100) / dblTotalBussiness, 2)
                Else
                    dblAchive = 0
                End If
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dtTemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblAchive = 0, " ", Format(dblAchive, "##,##0;(##,##0)"))
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If

                i += 1
            End While      ' Department Loop
            If Trim(strGroupID2) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeftSilver BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeft BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, " ", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, " ", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, " ", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & vbTab
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            dblActualMClosed = 0 : dblSubActualMClosed = 0 : dblActualYearClosed = 0 : dblSubActualYearClosed = 0 : dblActualOpenOrder = 0 : dblSubActualOpenOrder = 0 : dblTotalBussiness = 0 : dblSubTotalBussiness = 0 : dblTargetYear = 0 : dblSubTargetYear = 0
        End While       ' Customer Loop
        If MISReportFx.OpenMode = 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If
    End Sub

    Public Sub GenerateBussinessOnTimeDeliveryReport(ByVal dtTemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblAchive, dblActualMClosed, dblSubActualMClosed, dblActualYearClosed, dblSubActualYearClosed, _
        dblActualOpenOrder, dblSubActualOpenOrder, dblTotalBussiness, dblSubTotalBussiness, dblTargetYear, dblSubTargetYear As Double

        '----------------------------------------------------------
        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' nowrap>&nbsp;Turn Over Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Current<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>Last<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>%age<br /> Month</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>%age<br /> Yearly</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Turn Over Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Current<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>Last<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Month</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Yearly</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Current  Year" & vbTab _
               & "Last Year" & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy")) & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy")) & vbTab _
               & "%age Month" & vbTab _
               & "%age Yearly" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If

        While i < dtTemp.Rows.Count ' Customer Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then

                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = strGroupName1
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If

            While i < dtTemp.Rows.Count     'Department Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")

                dblActualMClosed = dtTemp.Rows(i).Item("ClosedMTDValue")
                dblActualYearClosed = dtTemp.Rows(i).Item("ClosedYTDValue")
                dblActualOpenOrder = dtTemp.Rows(i).Item("OpenOrderValue")
                dblTotalBussiness = Format(dtTemp.Rows(i).Item("ClosedYTDValue") + dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)")
                dblTargetYear = dtTemp.Rows(i).Item("BusinessProjection")


                dblSubActualMClosed += dblActualMClosed
                dblSubActualYearClosed += dblActualYearClosed
                dblSubActualOpenOrder += dblActualOpenOrder
                dblSubTotalBussiness += dblTotalBussiness
                dblSubTargetYear += dblTargetYear

                If dblTotalBussiness > 0 And dtTemp.Rows(i).Item("BusinessProjection") <> 0 Then
                    dblAchive = System.Math.Round((dtTemp.Rows(i).Item("BusinessProjection") * 100) / dblTotalBussiness, 2)
                Else
                    dblAchive = 0
                End If
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dtTemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblAchive = 0, " ", Format(dblAchive, "##,##0;(##,##0)"))
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If

                i += 1
            End While      ' Department Loop
            If Trim(strGroupID2) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeftSilver BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeft BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, " ", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, " ", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, " ", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & vbTab
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            dblActualMClosed = 0 : dblSubActualMClosed = 0 : dblActualYearClosed = 0 : dblSubActualYearClosed = 0 : dblActualOpenOrder = 0 : dblSubActualOpenOrder = 0 : dblTotalBussiness = 0 : dblSubTotalBussiness = 0 : dblTargetYear = 0 : dblSubTargetYear = 0
        End While       ' Customer Loop
        If MISReportFx.OpenMode = 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If
    End Sub

    Public Sub GenerateClaimsComparisonReport(ByVal dttemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblAchive, dblActualMClosed, dblSubActualMClosed, dblActualYearClosed, dblSubActualYearClosed, _
        dblActualOpenOrder, dblSubActualOpenOrder, dblTotalBussiness, dblSubTotalBussiness, dblTargetYear, dblSubTargetYear As Double
        '----------------------------------------------------------

        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' nowrap>&nbsp;Claims Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Current<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>Last<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>%age<br /> Month</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>%age<br /> Yearly</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Claims Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Current<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>Last<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Month</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Yearly</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Current Year" & vbTab _
               & "Last Year" & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy")) & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy")) & vbTab _
               & "%age Month" & vbTab _
               & "%age Yearly" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If

        While i < dttemp.Rows.Count ' Customer Loop
            strGroupID1 = dttemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dttemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = strGroupName1
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If

            While i < dttemp.Rows.Count     'Department Loop
                If strGroupID1 <> dttemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dttemp.Rows(i).Item("GroupID2")

                dblActualMClosed = dttemp.Rows(i).Item("CurrentYearValue")
                dblActualYearClosed = dttemp.Rows(i).Item("LastYearValue")
                dblActualOpenOrder = dttemp.Rows(i).Item("CurrMonth")
                dblTotalBussiness = dttemp.Rows(i).Item("TotalBusinessYTD")
                dblTargetYear = dttemp.Rows(i).Item("BusinessProjection")

                dblSubActualMClosed += dblActualMClosed
                dblSubActualYearClosed += dblActualYearClosed
                dblSubActualOpenOrder += dblActualOpenOrder
                dblSubTotalBussiness += dblTotalBussiness
                dblSubTargetYear += dblTargetYear


                If dttemp.Rows(i).Item("TotalBusinessYTD") > 0 And dttemp.Rows(i).Item("BusinessProjection") <> 0 Then
                    dblAchive = System.Math.Round((dttemp.Rows(i).Item("BusinessProjection") * 100) / dttemp.Rows(i).Item("TotalBusinessYTD"), 2)
                Else
                    dblAchive = 0
                End If
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dttemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblAchive = 0, " ", Format(dblAchive, "##,##0;(##,##0)"))
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
                i += 1
            End While      ' Department Loop
            If Trim(strGroupID2) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeftSilver BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeft BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, " ", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, " ", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, " ", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & vbTab _
                           & ""
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            dblActualMClosed = 0 : dblActualYearClosed = 0 : dblActualOpenOrder = 0 : dblTotalBussiness = 0 : dblTargetYear = 0
        End While       ' Customer Loop

        If MISReportFx.OpenMode = 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If
    End Sub

    Public Sub GenerateInspectionComparisonReport(ByVal dttemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblPassInspection, dblSubPassInspection, dblFailInspection, dblSubFailInspection, _
        dblAbortedInspection, dblSubAbortedInspection, dblTotalInspection, dblSubTotalInspection, dblGTotalInspection As Double
        '----------------------------------------------------------

        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' valign='bottom' align='left' nowrap>&nbsp;Inspection Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Pass</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Fail</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Aborted</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Total Inspection</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Inspection Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr  bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Pass</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Fail</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Aborted</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Total Inspection</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Pass" & vbTab _
               & "Fail" & vbTab _
               & "Aborted" & vbTab _
               & "Total Inspection" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If

        While i < dttemp.Rows.Count ' Customer Loop
            strGroupID1 = dttemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dttemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = strGroupName1
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If


            While i < dttemp.Rows.Count     'Department Loop
                If strGroupID1 <> dttemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dttemp.Rows(i).Item("GroupID2")

                dblPassInspection = dttemp.Rows(i).Item("PassInspection")
                dblFailInspection = dttemp.Rows(i).Item("FailInspection")
                dblAbortedInspection = dttemp.Rows(i).Item("AbortedInspection")
                dblTotalInspection = (dttemp.Rows(i).Item("PassInspection") + dttemp.Rows(i).Item("FailInspection") + dttemp.Rows(i).Item("AbortedInspection"))

                dblSubPassInspection += dblPassInspection
                dblSubFailInspection += dblFailInspection
                dblSubAbortedInspection += dblAbortedInspection
                dblSubTotalInspection += dblTotalInspection


                dblGTotalInspection += dblTotalInspection

                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblTotalInspection = 0, " ", dblTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblTotalInspection = 0, " ", dblTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dttemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), " ") & vbTab _
                           & IIf(dblTotalInspection = 0, " ", dblTotalInspection)
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
                i += 1
                dblTotalInspection = 0
            End While      ' Department Loop

            If Trim(strGroupID2) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubPassInspection = 0, "&nbsp;", dblSubPassInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottomSilver Font11px Bold'>" & IIf(dblSubFailInspection = 0, "&nbsp;", dblSubFailInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubAbortedInspection = 0, "&nbsp;", dblSubAbortedInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubTotalInspection = 0, "&nbsp;", dblSubTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubPassInspection = 0, "&nbsp;", dblSubPassInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottom Font11px Bold'>" & IIf(dblSubFailInspection = 0, "&nbsp;", dblSubFailInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubAbortedInspection = 0, "&nbsp;", dblSubAbortedInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubTotalInspection = 0, "&nbsp;", dblSubTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(dblSubPassInspection = 0, " ", dblSubPassInspection) & vbTab _
                           & IIf(dblSubFailInspection = 0, " ", dblSubFailInspection) & vbTab _
                           & IIf(dblSubAbortedInspection = 0, " ", dblSubAbortedInspection) & vbTab _
                           & IIf(dblSubTotalInspection = 0, " ", dblSubTotalInspection) & vbTab
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            dblSubTotalInspection = 0 : dblPassInspection = 0 : dblSubPassInspection = 0 : dblFailInspection = 0 : dblSubFailInspection = 0 : dblAbortedInspection = 0 : dblSubAbortedInspection = 0 : dblTotalInspection = 0 : dblSubTotalInspection = 0
        End While       ' Customer Loop

        If MISReportFx.OpenMode = 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='5' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='5'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='5' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='5'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If

    End Sub

    Private Sub ComplianceMain()

        If arrParamString(33) = "11" Then
            If Trim(arrParamString(81)) = "" Then Exit Sub
            strQry = " Select POHdr.CustomerID As GroupID2, ISNULL(fk10.DisplayName,'') As GroupName2, " & _
                " ISNULL(POHdr.VendorID, '') As GroupID1, ISNULL(fk20.DisplayName, '') As GroupName1 " & _
                " From POMISSummary POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
                " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
                " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
                "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
                " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )" & _
                " And PoHdr.CustomerID = " & Trim(arrParamString(81)) & " " & _
                " Group by POHdr.VendorID, fk20.DisplayName, POHdr.CustomerID , fk10.DisplayName"
        ElseIf arrParamString(33) = "1" Then
            If Trim(arrParamString(82)) = "" Then Exit Sub
            strQry = " Select POHdr.CustomerID As GroupID2, ISNULL(fk10.DisplayName,'') As GroupName2, " & _
                " ISNULL(POHdr.VendorID, '') As GroupID1,  ISNULL(fk20.DisplayName, '') As GroupName1 " & _
                " From POMISSummary POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
                " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
                " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
                "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
                " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )" & _
                " And PoHdr.VendorID = " & Trim(arrParamString(82)) & " " & _
                " Group by POHdr.CustomerID , fk10.DisplayName, POHdr.VendorID, fk20.DisplayName"
        Else

        End If
        ds = MISReportFx.CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Exit Sub

        If Val(arrParamString(65)) = 1 Then GenerateComplianceHeader(ds.Tables(0))

    End Sub
    Public Sub GenerateComplianceHeader(ByVal dtTemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupName2, strGroupID2 As String
        Dim dtTempNew As DataTable
        '----------------------------------------------------------
        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' valign='bottom' align='left' nowrap>&nbsp;Compliance</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Activity</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Color</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Pass / Fail</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Re-Audit</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Compliance</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr  bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Activity</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Color</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Pass / Fail</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Re-Audit</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Activity" & vbTab _
                  & "Color" & vbTab _
                  & "Pass / Fail" & vbTab _
                  & "Re-Audit" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If
        strGroupID1 = dtTemp.Rows(0).Item("GroupID1")
        strGroupName1 = Trim(dtTemp.Rows(0).Item("GroupName1"))

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = strGroupName1
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If


        While i < dtTemp.Rows.Count ' Customer Loop
            strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
            strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
            If strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
            dtTempNew = GenerateComplianceDetails(strGroupID2, strGroupID1)
            If dtTempNew.Rows.Count > 0 Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & MISReportFx.CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), MISReportFx.DateFormat) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & MISReportFx.CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), MISReportFx.DateFormat) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dtTemp.Rows(i).Item("GroupName2")) & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), " ") & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), " ") & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), " ") & vbTab _
                       & MISReportFx.CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), MISReportFx.DateFormat)
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            i += 1
        End While       ' Customer Loop

        If MISReportFx.OpenMode = 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='6' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='6' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='6'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If
    End Sub
    Private Function GenerateComplianceDetails(ByVal strCustomerID As String, ByVal strVendorID As String) As DataTable
        Dim strView As String

        strView = " Select aComp.AssoID As CustomerID, aComp.pRowID As CustomerComplianceRowID, " & _
            " aComp.ComplianceRowID  As ComplianceID, mComp.Descr As ComplianceDescr, ISNULL(cGrade.pRowID,'') As ComplianceGradeID, " & _
            " ISNULL(cGrade.CriteriaDescr,'') As GradeDescr, ISNULL(cGrade.Color,'white') As GradeColor, " & _
            " ISNULL(cGrade.SignDescr,'<') As SignDescr, ISNULL(cGrade.Marks,100) As MarksRequired, " & _
            " ISNULL(vComp.VendorID,'') As VendorID, ISNULL(vComp.pRowID,'') As VendorComplianceRowID, " & _
            " ISNULL(vComp.ComplianceCriteriaID,'') As VendorGradeID, ISNULL(vComp.MarksObtained,0) As MarksObtained, " & _
            " Pass = Case ISNULL(cGrade.SignDescr,'<') " & _
            " 	    When '<' Then (Case When ISNULL(vComp.MarksObtained,0) >= ISNULL(cGrade.Marks,100) Then 'Pass' Else 'Fail' End) " & _
            " 	    Else (Case When ISNULL(vComp.pRowID,'') <> '' Then 'Pass' Else 'Fail' End) " & _
            "             End, vComp.ReauditDate As  ReauditDate " & _
            " From AssoCustomerCompliance aComp " & _
            " Inner Join ComplianceHeader mComp on mComp.pRowID = aComp.ComplianceRowID " & _
            " Left Join ComplianceCriteria cGrade on cGrade.pRowID = aComp.ComplianceRateID " & _
            " Left Join AssoComplianceHeader vComp on vComp.ComplianceID = aComp.ComplianceRowID " & _
            "       " & IIf(Trim(strVendorID) = "", "", " And vComp.VendorID = '" & Trim(strVendorID) & "' ") & " " & _
            " 	    And vComp.pRowID in (Select Top 1 c1.pRowID From AssoComplianceHeader c1 " & _
            " 	                            Where c1.VendorID = vComp.VendorID And c1.ComplianceID = vComp.ComplianceID And c1.Status=1 " & _
            " 	                            Order by c1.AuditDate Desc) "

        strQry = " Select tbl.ComplianceDescr, Grade = ISNULL(tbl.GradeDescr,'') +' ('+ ISNULL(tbl.SignDescr,'') + lTrim(rTrim(ISNULL(tbl.MarksRequired,0))) +')', " & _
            " ISNULL(tbl.VendorComplianceRowID,'') As VendorComplianceRowID, tbl.MarksObtained, tbl.Pass, " & _
            " GradeObtained = (Case tbl.VendorGradeID  When '' Then '' Else ISNULL(vGrade.CriteriaDescr,'') +' ('+ ISNULL(vGrade.SignDescr,'') + lTrim(rTrim(ISNULL(vGrade.Marks,0))) +')' End), " & _
            " Tbl.ReauditDate " & _
            " From (" & strView & ") tbl " & _
            " Left Join ComplianceCriteria vGrade on vGrade.pRowID = tbl.VendorGradeID " & _
            " Left Join AssoHeader  Vend on Vend.pRowID = tbl.VendorID " & _
            " Left Join AssoHeader Cust on Cust.pRowID = tbl.CustomerID " & _
            " Where tbl.CustomerID = '" & Trim(strCustomerID) & "' " & _
            " Order by tbl.CustomerComplianceRowID "

        ds = MISReportFx.CommonFxn.GetData(strQry)
        GenerateComplianceDetails = ds.Tables(0)
        Return GenerateComplianceDetails

    End Function
#End Region

#Region " Support Functions "
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
        strXValueIdx = Val(arrParamString(33))     ' 12

        ' -- Work on XValue ------------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx), 0, 0, 0)
        strXCaption = Trim(colXValue.Item("XValueCaption"))
        strXValue = Trim(colXValue.Item("XValueDs"))
        strXValueIDs = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        ' ------------------------------------------------------------------
        Return strSRJoinON
    End Function
#End Region

End Class

Public Class BusinessSnapshotV1
    Private MISReportFx As MISReports
    Private ds As DataSet
    ' Private dt0, dt1, dt2, dt3 As DataTable

    Private arrParamString(), arrMoreParamInfo() As String
    Private ReportQuery, strQry, strBaseQry, strFinYearID, strFinYearName, dtYearOpen, dtYearClose, strTemp As String

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        Dim intLoop As Integer
        For intLoop = 81 To 119
            If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
            End If
        Next
        ' ------------------------------------------------------------

        ' ---- More Criteria -----------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)
        ' ------------------------------------------------------------

    End Sub


    Public Sub GenerateMISReport()

        Dim strQry As String
        Dim strAssoIDstring As String
        Dim dtFrom As Collection

        strQry = "" : ReportQuery = "" : strAssoIDstring = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Get Fiscal Tear ------------------------------------------
        dtFrom = MISReportFx.CommonFxn.GetFiscalYear(arrParamString(2))
        strFinYearID = dtFrom.Item(1)
        strFinYearName = dtFrom.Item(2)
        dtYearOpen = dtFrom.Item(4)
        dtYearClose = dtFrom.Item(5)
        ' ---------------------------------------------------------------

        ' ---- Build Query ----------------------------------------------
        strQry = " Select POHdr.CustomerID As GroupID" & IIf(arrParamString(33) = "1", "1", "2") & " , ISNULL(fk10.DisplayName,'') As GroupName" & IIf(arrParamString(33) = "1", "1", "2") & ", " & _
            " ISNULL(POHdr.VendorID, '') As GroupID" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " ISNULL(fk20.DisplayName, '') As GroupName" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " ClosedMTDValue = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ClosedYTDValue = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
            " OpenOrderValue = SUM(Case When POMIS.Status = 0 Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), SUM(ISNULL(AssoProj.BusinessProjection,0)) As BusinessProjection " & _
            " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
            " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
            " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
            " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
            "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
            " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )"

        If MISReportFx.CommonFxn.User.ContactType = 1 Then          ' Customer
            strQry &= " And POHdr.CustomerID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        ElseIf MISReportFx.CommonFxn.User.ContactType = 2 Then      ' Vendor
            strQry &= " And POHdr.VendorID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        Else
            strQry &= " AND ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.CommonFxn.User.ID & "'),'-1') >= 0 "
        End If

        If Trim(arrParamString(81)) <> "" Then strQry &= " And POHdr.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strQry &= " And POHdr.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")

        If Trim(arrParamString(33)) = "1" Then
            strQry &= "Group by POHdr.CustomerID, ISNULL(fk10.DisplayName,''), ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, '')"
        Else
            strQry &= "Group by ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, ''), POHdr.CustomerID, ISNULL(fk10.DisplayName,'') "
        End If

        ' '' -----------------------------------------------------------------
        strQry &= "            " & Chr(253) & "            " & _
            " Select POHdr.CustomerID As GroupID" & IIf(arrParamString(33) = "1", "1", "2") & " , ISNULL(fk10.DisplayName,'') As GroupName" & IIf(arrParamString(33) = "1", "1", "2") & ", " & _
            " ISNULL(POHdr.VendorID, '') As GroupID" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " ISNULL(fk20.DisplayName, '') As GroupName" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " ClosedMTDValue = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ClosedYTDValue = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
            " OpenOrderValue = SUM(Case When POMIS.Status = 0 Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), SUM(ISNULL(AssoProj.BusinessProjection,0)) As BusinessProjection " & _
            " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
            " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
            " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
            " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
            "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
            " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )"

        If MISReportFx.CommonFxn.User.ContactType = 1 Then          ' Customer
            strQry &= " And POHdr.CustomerID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        ElseIf MISReportFx.CommonFxn.User.ContactType = 2 Then      ' Vendor
            strQry &= " And POHdr.VendorID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        Else
            strQry &= " AND ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.CommonFxn.User.ID & "'),'-1') >= 0 "
        End If

        If Trim(arrParamString(81)) <> "" Then strQry &= " And POHdr.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strQry &= " And POHdr.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")

        If Trim(arrParamString(33)) = "1" Then
            strQry &= "Group by POHdr.CustomerID, ISNULL(fk10.DisplayName,''), ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, '')"
        Else
            strQry &= "Group by ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, ''), POHdr.CustomerID, ISNULL(fk10.DisplayName,'') "
        End If

        ' '' -----------------------------------------------------------------
        strQry &= "            " & Chr(253) & "            " & _
             " Select tbl.CustomerID As GroupID" & IIf(arrParamString(33) = "1", "1", "2") & " , tbl.CustomerName As GroupName" & IIf(arrParamString(33) = "1", "1", "2") & ", tbl.VendorID As GroupID" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
             " tbl.VendorName As GroupName" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
             " ISNULL(tbl.DepartmentID,'') As GroupID3, ISNULL(tbl.DeptName, '') As GroupName3,  " & _
             " SUM(tbl.CurrentYearValue) As CurrentYearValue, " & _
             " SUM(tbl.LastYearValue) As LastYearValue, SUM(tbl.CurrMonth) As CurrMonth, 0 As TotalBusinessYTD, " & _
             " ISNULL(AssoProj.BusinessProjection,0) As BusinessProjection  " & _
             " From ( Select ClaimHdr.CustomerID, Cust.DisplayName As CustomerName, ClaimHdr.VendorID, Vend.DisplayName As VendorName, ClaimHdr.DepartmentID, ISNULL(GenDept.MainDescr,'') As DeptName, ClaimHdr.ClaimDt, " & _
             " CurrentYearValue = (Case When ClaimHdr.ClaimDt is not null And (Month(ClaimHdr.ClaimDt) + (Year(ClaimHdr.ClaimDt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then ClaimHdr.ClaimAmt * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
             " LastYearValue = (Case When ClaimHdr.ClaimDt is not null And ClaimHdr.ClaimDt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then ClaimHdr.ClaimAmt * ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
             " CurrMonth = (Case When ClaimHdr.ClaimAmt = 0 Then 0 Else ClaimHdr.ClaimAmt * ISNULL(gdCurr.ConvUS,1) End), 0 as ArchievePage " & _
             " From ClaimHdr " & _
             " Inner Join AssoHeader Cust On Cust.pRowID = ClaimHdr.CustomerID " & _
             " Inner Join AssoHeader Vend On Vend.pRowID = ClaimHdr.VendorID " & _
             " Left Join AssoDepartment aDept On aDept.pRowID = ClaimHdr.DepartmentID " & _
             " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
             " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(ClaimHdr.Currency,'') " & _
             " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
             " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
             " Left Join ClaimInv On claimInv.ClaimHdrID = ClaimHdr.pRowID  " & _
             " Left Join ClaimPODtl On ClaimPODtl.ClaimHdrID = ClaimHdr.pRowID  "

        If MISReportFx.CommonFxn.User.ContactType = 1 Then          ' Customer
            strQry &= " And Hdr.CustomerID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        ElseIf MISReportFx.CommonFxn.User.ContactType = 2 Then      ' Vendor
            strQry &= " And Hdr.VendorID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        End If

        strQry &= " ) tbl " & _
            " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = tbl.CustomerID " & _
            "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(tbl.DepartmentID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' Where 1=1"

        If Trim(arrParamString(81)) <> "" Then strQry &= " And Tbl.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strQry &= " And Tbl.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
        ' If Trim(arrParamString(84)) <> "" Then strQry &= " And Tbl.DepartmentID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")

        If Trim(arrParamString(33)) = "1" Then
            strQry &= "Group by tbl.CustomerID, tbl.CustomerName, tbl.VendorID, tbl.VendorName, tbl.DepartmentID, tbl.DeptName, AssoProj.BusinessProjection  "
        Else
            strQry &= "Group by tbl.VendorID, tbl.VendorName, tbl.CustomerID, tbl.CustomerName, tbl.DepartmentID, tbl.DeptName, AssoProj.BusinessProjection "
        End If
        ' '' -----------------------------------------------------------------
        strQry &= "            " & Chr(253) & "            " & _
            " Select tbl.CustomerID As GroupID" & IIf(arrParamString(33) = "1", "1", "2") & " , tbl.CustomerName As GroupName" & IIf(arrParamString(33) = "1", "1", "2") & ", tbl.VendorID As GroupID" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " tbl.VendorName As GroupName" & IIf(arrParamString(33) = "11", "1", "2") & ", " & _
            " Sum(tbl.PassInspection) As PassInspection, " & _
            " Sum(tbl.FailInspection) As FailInspection, Sum(tbl.AbortedInspection) As AbortedInspection  " & _
            " From ( Select QRFeedbackhdr.CustomerID, Cust.DisplayName As CustomerName, QRFeedbackhdr.VendorID, Vend.DisplayName As VendorName, QRFeedbackhdr.InspectionDt, " & _
            " PassInspection = (Case When QRFeedbackhdr.Status in (40,45,50) Then 1 Else 0 End), " & _
            " FailInspection = (Case When QRFeedbackhdr.Status in (60,62) Then 1 Else 0 End), " & _
            " AbortedInspection = (Case When QRFeedbackhdr.Status = 20 Then 1 Else 0 End) " & _
            " From QRFeedbackhdr " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = QRFeedbackhdr.CustomerID  " & _
            " Inner Join AssoHeader Vend On Vend.pRowID = QRFeedbackhdr.VendorID  " & _
            " Where QRFeedbackhdr.Status in (20,40,45,50,60,62) "

        'If MISReportFx.CommonFxn.User.ContactType = 1 Then          ' Customer
        '    strQry &= " And QRFeedbackhdr.CustomerID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        'ElseIf MISReportFx.CommonFxn.User.ContactType = 2 Then      ' Vendor
        '    strQry &= " And QRFeedbackhdr.VendorID = '" & MISReportFx.CommonFxn.User.ContactID & "' "
        'Else
        '    strQry &= " AND ISNULL((" & POFxn.GetQRTeamMode("QRFeedbackhdr", MISReportFx.CommonFxn.User.ID) & "),'-1') >= 0 "
        'End If
        strQry &= " ) tbl Where 1=1"


        If Trim(arrParamString(81)) <> "" Then strQry &= " And Tbl.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strQry &= " And Tbl.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")

        If Trim(arrParamString(33)) = "1" Then
            strQry &= "Group by tbl.CustomerID, tbl.CustomerName, tbl.VendorID, tbl.VendorName "
        Else
            strQry &= "Group by tbl.VendorID, tbl.VendorName, tbl.CustomerID, tbl.CustomerName "
        End If
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then         ' To generate Error

            End If

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If ds.Tables(0).Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, ds.Tables(0))
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        If Val(arrParamString(61)) = 1 Then GenerateBussinessTurnOverReport(ds.Tables(0))
        If Val(arrParamString(62)) = 1 Then GenerateBussinessOnTimeDeliveryReport(ds.Tables(1))
        If Val(arrParamString(63)) = 1 Then GenerateClaimsComparisonReport(ds.Tables(2))
        If Val(arrParamString(64)) = 1 Then GenerateInspectionComparisonReport(ds.Tables(3))
        If Val(arrParamString(65)) = 1 Then ComplianceMain()
        ' ---------------------------------------------------------------

    End Sub

    Public Sub GenerateBussinessTurnOverReport(ByVal dtTemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblAchive, dblActualMClosed, dblSubActualMClosed, dblActualYearClosed, dblSubActualYearClosed, _
        dblActualOpenOrder, dblSubActualOpenOrder, dblTotalBussiness, dblSubTotalBussiness, dblTargetYear, dblSubTargetYear As Double

        '----------------------------------------------------------
        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' nowrap>&nbsp;Turn Over Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Current<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>Last<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>%age<br /> Month</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>%age<br /> Yearly</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Turn Over Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Current<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>Last<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Month</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Yearly</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Current  Year" & vbTab _
               & "Last Year" & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy")) & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy")) & vbTab _
               & "%age Month" & vbTab _
               & "%age Yearly" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If

        While i < dtTemp.Rows.Count ' Customer Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then

                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = strGroupName1
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If

            While i < dtTemp.Rows.Count     'Department Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")

                dblActualMClosed = dtTemp.Rows(i).Item("ClosedMTDValue")
                dblActualYearClosed = dtTemp.Rows(i).Item("ClosedYTDValue")
                dblActualOpenOrder = dtTemp.Rows(i).Item("OpenOrderValue")
                dblTotalBussiness = Format(dtTemp.Rows(i).Item("ClosedYTDValue") + dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)")
                dblTargetYear = dtTemp.Rows(i).Item("BusinessProjection")


                dblSubActualMClosed += dblActualMClosed
                dblSubActualYearClosed += dblActualYearClosed
                dblSubActualOpenOrder += dblActualOpenOrder
                dblSubTotalBussiness += dblTotalBussiness
                dblSubTargetYear += dblTargetYear

                If dblTotalBussiness > 0 And dtTemp.Rows(i).Item("BusinessProjection") <> 0 Then
                    dblAchive = System.Math.Round((dtTemp.Rows(i).Item("BusinessProjection") * 100) / dblTotalBussiness, 2)
                Else
                    dblAchive = 0
                End If
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dtTemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblAchive = 0, " ", Format(dblAchive, "##,##0;(##,##0)"))
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If

                i += 1
            End While      ' Department Loop
            If Trim(strGroupID2) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeftSilver BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeft BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, " ", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, " ", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, " ", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & vbTab
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            dblActualMClosed = 0 : dblSubActualMClosed = 0 : dblActualYearClosed = 0 : dblSubActualYearClosed = 0 : dblActualOpenOrder = 0 : dblSubActualOpenOrder = 0 : dblTotalBussiness = 0 : dblSubTotalBussiness = 0 : dblTargetYear = 0 : dblSubTargetYear = 0
        End While       ' Customer Loop
        If MISReportFx.OpenMode = 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If
    End Sub

    Public Sub GenerateBussinessOnTimeDeliveryReport(ByVal dtTemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblAchive, dblActualMClosed, dblSubActualMClosed, dblActualYearClosed, dblSubActualYearClosed, _
        dblActualOpenOrder, dblSubActualOpenOrder, dblTotalBussiness, dblSubTotalBussiness, dblTargetYear, dblSubTargetYear As Double

        '----------------------------------------------------------
        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' nowrap>&nbsp;Turn Over Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Current<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>Last<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>%age<br /> Month</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>%age<br /> Yearly</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Turn Over Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Current<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>Last<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Month</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Yearly</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Current  Year" & vbTab _
               & "Last Year" & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy")) & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy")) & vbTab _
               & "%age Month" & vbTab _
               & "%age Yearly" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If

        While i < dtTemp.Rows.Count ' Customer Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then

                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = strGroupName1
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If

            While i < dtTemp.Rows.Count     'Department Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")

                dblActualMClosed = dtTemp.Rows(i).Item("ClosedMTDValue")
                dblActualYearClosed = dtTemp.Rows(i).Item("ClosedYTDValue")
                dblActualOpenOrder = dtTemp.Rows(i).Item("OpenOrderValue")
                dblTotalBussiness = Format(dtTemp.Rows(i).Item("ClosedYTDValue") + dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)")
                dblTargetYear = dtTemp.Rows(i).Item("BusinessProjection")


                dblSubActualMClosed += dblActualMClosed
                dblSubActualYearClosed += dblActualYearClosed
                dblSubActualOpenOrder += dblActualOpenOrder
                dblSubTotalBussiness += dblTotalBussiness
                dblSubTargetYear += dblTargetYear

                If dblTotalBussiness > 0 And dtTemp.Rows(i).Item("BusinessProjection") <> 0 Then
                    dblAchive = System.Math.Round((dtTemp.Rows(i).Item("BusinessProjection") * 100) / dblTotalBussiness, 2)
                Else
                    dblAchive = 0
                End If
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dtTemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblAchive = 0, " ", Format(dblAchive, "##,##0;(##,##0)"))
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If

                i += 1
            End While      ' Department Loop
            If Trim(strGroupID2) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeftSilver BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeft BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, " ", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, " ", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, " ", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & vbTab
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            dblActualMClosed = 0 : dblSubActualMClosed = 0 : dblActualYearClosed = 0 : dblSubActualYearClosed = 0 : dblActualOpenOrder = 0 : dblSubActualOpenOrder = 0 : dblTotalBussiness = 0 : dblSubTotalBussiness = 0 : dblTargetYear = 0 : dblSubTargetYear = 0
        End While       ' Customer Loop
        If MISReportFx.OpenMode = 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If
    End Sub

    Public Sub GenerateClaimsComparisonReport(ByVal dttemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblAchive, dblActualMClosed, dblSubActualMClosed, dblActualYearClosed, dblSubActualYearClosed, _
        dblActualOpenOrder, dblSubActualOpenOrder, dblTotalBussiness, dblSubTotalBussiness, dblTargetYear, dblSubTargetYear As Double
        '----------------------------------------------------------

        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' nowrap>&nbsp;Claims Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Current<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>Last<br />Year</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>%age<br /> Month</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>%age<br /> Yearly</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Claims Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Current<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>Last<br />Year</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Month</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Yearly</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Current Year" & vbTab _
               & "Last Year" & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(5), "MMM/yyyy")) & vbTab _
               & "Month" & (Format(MISReportFx.CommonFxn.FiscalYear.Item(4), "MMM/yyyy")) & vbTab _
               & "%age Month" & vbTab _
               & "%age Yearly" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If

        While i < dttemp.Rows.Count ' Customer Loop
            strGroupID1 = dttemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dttemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = strGroupName1
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If

            While i < dttemp.Rows.Count     'Department Loop
                If strGroupID1 <> dttemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dttemp.Rows(i).Item("GroupID2")

                dblActualMClosed = dttemp.Rows(i).Item("CurrentYearValue")
                dblActualYearClosed = dttemp.Rows(i).Item("LastYearValue")
                dblActualOpenOrder = dttemp.Rows(i).Item("CurrMonth")
                dblTotalBussiness = dttemp.Rows(i).Item("TotalBusinessYTD")
                dblTargetYear = dttemp.Rows(i).Item("BusinessProjection")

                dblSubActualMClosed += dblActualMClosed
                dblSubActualYearClosed += dblActualYearClosed
                dblSubActualOpenOrder += dblActualOpenOrder
                dblSubTotalBussiness += dblTotalBussiness
                dblSubTargetYear += dblTargetYear


                If dttemp.Rows(i).Item("TotalBusinessYTD") > 0 And dttemp.Rows(i).Item("BusinessProjection") <> 0 Then
                    dblAchive = System.Math.Round((dttemp.Rows(i).Item("BusinessProjection") * 100) / dttemp.Rows(i).Item("TotalBusinessYTD"), 2)
                Else
                    dblAchive = 0
                End If
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dttemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblAchive = 0, " ", Format(dblAchive, "##,##0;(##,##0)"))
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
                i += 1
            End While      ' Department Loop
            If Trim(strGroupID2) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeftSilver BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align=right class='BorderLeft BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, " ", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, " ", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, " ", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & vbTab _
                           & ""
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            dblActualMClosed = 0 : dblActualYearClosed = 0 : dblActualOpenOrder = 0 : dblTotalBussiness = 0 : dblTargetYear = 0
        End While       ' Customer Loop

        If MISReportFx.OpenMode = 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='7'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If
    End Sub

    Public Sub GenerateInspectionComparisonReport(ByVal dttemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblPassInspection, dblSubPassInspection, dblFailInspection, dblSubFailInspection, _
        dblAbortedInspection, dblSubAbortedInspection, dblTotalInspection, dblSubTotalInspection, dblGTotalInspection As Double
        '----------------------------------------------------------

        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' valign='bottom' align='left' nowrap>&nbsp;Inspection Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Pass</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Fail</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Aborted</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Total Inspection</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Inspection Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr  bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Pass</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Fail</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Aborted</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Total Inspection</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Pass" & vbTab _
               & "Fail" & vbTab _
               & "Aborted" & vbTab _
               & "Total Inspection" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If

        While i < dttemp.Rows.Count ' Customer Loop
            strGroupID1 = dttemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dttemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = strGroupName1
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If


            While i < dttemp.Rows.Count     'Department Loop
                If strGroupID1 <> dttemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dttemp.Rows(i).Item("GroupID2")

                dblPassInspection = dttemp.Rows(i).Item("PassInspection")
                dblFailInspection = dttemp.Rows(i).Item("FailInspection")
                dblAbortedInspection = dttemp.Rows(i).Item("AbortedInspection")
                dblTotalInspection = (dttemp.Rows(i).Item("PassInspection") + dttemp.Rows(i).Item("FailInspection") + dttemp.Rows(i).Item("AbortedInspection"))

                dblSubPassInspection += dblPassInspection
                dblSubFailInspection += dblFailInspection
                dblSubAbortedInspection += dblAbortedInspection
                dblSubTotalInspection += dblTotalInspection


                dblGTotalInspection += dblTotalInspection

                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblTotalInspection = 0, " ", dblTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblTotalInspection = 0, " ", dblTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dttemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), " ") & vbTab _
                           & IIf(dblTotalInspection = 0, " ", dblTotalInspection)
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
                i += 1
                dblTotalInspection = 0
            End While      ' Department Loop

            If Trim(strGroupID2) <> "" Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubPassInspection = 0, "&nbsp;", dblSubPassInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottomSilver Font11px Bold'>" & IIf(dblSubFailInspection = 0, "&nbsp;", dblSubFailInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubAbortedInspection = 0, "&nbsp;", dblSubAbortedInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubTotalInspection = 0, "&nbsp;", dblSubTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='silver'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubPassInspection = 0, "&nbsp;", dblSubPassInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderBottom Font11px Bold'>" & IIf(dblSubFailInspection = 0, "&nbsp;", dblSubFailInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubAbortedInspection = 0, "&nbsp;", dblSubAbortedInspection) & " </td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubTotalInspection = 0, "&nbsp;", dblSubTotalInspection) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(dblSubPassInspection = 0, " ", dblSubPassInspection) & vbTab _
                           & IIf(dblSubFailInspection = 0, " ", dblSubFailInspection) & vbTab _
                           & IIf(dblSubAbortedInspection = 0, " ", dblSubAbortedInspection) & vbTab _
                           & IIf(dblSubTotalInspection = 0, " ", dblSubTotalInspection) & vbTab
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            dblSubTotalInspection = 0 : dblPassInspection = 0 : dblSubPassInspection = 0 : dblFailInspection = 0 : dblSubFailInspection = 0 : dblAbortedInspection = 0 : dblSubAbortedInspection = 0 : dblTotalInspection = 0 : dblSubTotalInspection = 0
        End While       ' Customer Loop

        If MISReportFx.OpenMode = 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='5' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='5'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='5' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='5'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If

    End Sub


    Private Sub ComplianceMain()

        If arrParamString(33) = "11" Then
            If Trim(arrParamString(81)) = "" Then Exit Sub
            strQry = " Select POHdr.CustomerID As GroupID2, ISNULL(fk10.DisplayName,'') As GroupName2, " & _
                " ISNULL(POHdr.VendorID, '') As GroupID1, ISNULL(fk20.DisplayName, '') As GroupName1 " & _
                " From POMISSummary POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
                " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
                " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
                "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
                " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )" & _
                " And PoHdr.CustomerID = " & Trim(arrParamString(81)) & " " & _
                " Group by POHdr.VendorID, fk20.DisplayName, POHdr.CustomerID , fk10.DisplayName"
        ElseIf arrParamString(33) = "1" Then
            If Trim(arrParamString(82)) = "" Then Exit Sub
            strQry = " Select POHdr.CustomerID As GroupID2, ISNULL(fk10.DisplayName,'') As GroupName2, " & _
                " ISNULL(POHdr.VendorID, '') As GroupID1,  ISNULL(fk20.DisplayName, '') As GroupName1 " & _
                " From POMISSummary POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
                " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
                " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
                "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
                " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )" & _
                " And PoHdr.VendorID = " & Trim(arrParamString(82)) & " " & _
                " Group by POHdr.CustomerID , fk10.DisplayName, POHdr.VendorID, fk20.DisplayName"
        Else

        End If
        ds = MISReportFx.CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Exit Sub

        If Val(arrParamString(65)) = 1 Then GenerateComplianceHeader(ds.Tables(0))

    End Sub

    Public Sub GenerateComplianceHeader(ByVal dtTemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupName2, strGroupID2 As String
        Dim dtTempNew As DataTable
        '----------------------------------------------------------
        i = 0 : j = 0

        strGroupID2 = ""

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' valign='bottom' align='left' nowrap>&nbsp;Compliance</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Activity</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Color</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Pass / Fail</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<th align=left valign=middle class='BorderRightWhite'>Re-Audit</th>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='#26966c'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Compliance</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr  bgcolor='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamString(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Activity</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Color</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Pass / Fail</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderBottom BorderRight'>Re-Audit</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = IIf(Trim(arrParamString(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Activity" & vbTab _
                  & "Color" & vbTab _
                  & "Pass / Fail" & vbTab _
                  & "Re-Audit" & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If
        strGroupID1 = dtTemp.Rows(0).Item("GroupID1")
        strGroupName1 = Trim(dtTemp.Rows(0).Item("GroupName1"))

        If MISReportFx.OpenMode = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr bgcolor='lightyellow'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strTemp = strGroupName1
            MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
        End If


        While i < dtTemp.Rows.Count ' Customer Loop
            strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
            strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
            If strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
            dtTempNew = GenerateComplianceDetails(strGroupID2, strGroupID1)
            If dtTempNew.Rows.Count > 0 Then
                If MISReportFx.OpenMode = 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottomSilver Font11px'>" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & MISReportFx.CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), MISReportFx.DateFormat) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & MISReportFx.CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), MISReportFx.DateFormat) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strTemp = Trim(dtTemp.Rows(i).Item("GroupName2")) & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), " ") & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), " ") & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), " ") & vbTab _
                       & MISReportFx.CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), MISReportFx.DateFormat)
                    MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
                End If
            End If
            i += 1
        End While       ' Customer Loop

        If MISReportFx.OpenMode = 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='6' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='6' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='6'>&nbsp;</td></tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                MISReportFx.PutValue(MISReportFx.OpenMode, strTemp)
            End If
        End If
    End Sub

    Private Function GenerateComplianceDetails(ByVal strCustomerID As String, ByVal strVendorID As String) As DataTable
        Dim strView As String

        strView = " Select aComp.AssoID As CustomerID, aComp.pRowID As CustomerComplianceRowID, " & _
            " aComp.ComplianceRowID  As ComplianceID, mComp.Descr As ComplianceDescr, ISNULL(cGrade.pRowID,'') As ComplianceGradeID, " & _
            " ISNULL(cGrade.CriteriaDescr,'') As GradeDescr, ISNULL(cGrade.Color,'white') As GradeColor, " & _
            " ISNULL(cGrade.SignDescr,'<') As SignDescr, ISNULL(cGrade.Marks,100) As MarksRequired, " & _
            " ISNULL(vComp.VendorID,'') As VendorID, ISNULL(vComp.pRowID,'') As VendorComplianceRowID, " & _
            " ISNULL(vComp.ComplianceCriteriaID,'') As VendorGradeID, ISNULL(vComp.MarksObtained,0) As MarksObtained, " & _
            " Pass = Case ISNULL(cGrade.SignDescr,'<') " & _
            " 	    When '<' Then (Case When ISNULL(vComp.MarksObtained,0) >= ISNULL(cGrade.Marks,100) Then 'Pass' Else 'Fail' End) " & _
            " 	    Else (Case When ISNULL(vComp.pRowID,'') <> '' Then 'Pass' Else 'Fail' End) " & _
            "             End, vComp.ReauditDate As  ReauditDate " & _
            " From AssoCustomerCompliance aComp " & _
            " Inner Join ComplianceHeader mComp on mComp.pRowID = aComp.ComplianceRowID " & _
            " Left Join ComplianceCriteria cGrade on cGrade.pRowID = aComp.ComplianceRateID " & _
            " Left Join AssoComplianceHeader vComp on vComp.ComplianceID = aComp.ComplianceRowID " & _
            "       " & IIf(Trim(strVendorID) = "", "", " And vComp.VendorID = '" & Trim(strVendorID) & "' ") & " " & _
            " 	    And vComp.pRowID in (Select Top 1 c1.pRowID From AssoComplianceHeader c1 " & _
            " 	                            Where c1.VendorID = vComp.VendorID And c1.ComplianceID = vComp.ComplianceID And c1.Status=1 " & _
            " 	                            Order by c1.AuditDate Desc) "

        strQry = " Select tbl.ComplianceDescr, Grade = ISNULL(tbl.GradeDescr,'') +' ('+ ISNULL(tbl.SignDescr,'') + lTrim(rTrim(ISNULL(tbl.MarksRequired,0))) +')', " & _
            " ISNULL(tbl.VendorComplianceRowID,'') As VendorComplianceRowID, tbl.MarksObtained, tbl.Pass, " & _
            " GradeObtained = (Case tbl.VendorGradeID  When '' Then '' Else ISNULL(vGrade.CriteriaDescr,'') +' ('+ ISNULL(vGrade.SignDescr,'') + lTrim(rTrim(ISNULL(vGrade.Marks,0))) +')' End), " & _
            " Tbl.ReauditDate " & _
            " From (" & strView & ") tbl " & _
            " Left Join ComplianceCriteria vGrade on vGrade.pRowID = tbl.VendorGradeID " & _
            " Left Join AssoHeader  Vend on Vend.pRowID = tbl.VendorID " & _
            " Left Join AssoHeader Cust on Cust.pRowID = tbl.CustomerID " & _
            " Where tbl.CustomerID = '" & Trim(strCustomerID) & "' " & _
            " Order by tbl.CustomerComplianceRowID "

        ds = MISReportFx.CommonFxn.GetData(strQry)
        GenerateComplianceDetails = ds.Tables(0)
        Return GenerateComplianceDetails

    End Function
End Class
