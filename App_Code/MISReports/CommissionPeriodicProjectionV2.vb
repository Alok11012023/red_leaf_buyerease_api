Imports Microsoft.VisualBasic

Public Class CommissionPeriodicProjectionV2
    Private MISReportFx As MISReports
    Public CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3), strInclude As String
    Private strJoinON, strRowDataString, strAddOnWhere, strYValueDivisor, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat, strValue, _
        strAgentCaption As String
    Private dtDate1, dtDate2 As Date
    Private intReportLevel, intLeadTime, intTopN, intSummary As Integer
    Private blnPrintDetail, blnShowContribution, blnShowVariance, blnAgentCommission, blnCommissionDaysSetting, bIncludeOthers, blnShowAgentComm, blnShowCustComm, _
        blnShowVendorComm As Boolean
    Private dtTemp, dtCol As DataTable
    Private ds As DataSet

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        MISReportFx.blnHeaderFreeze = True
        CommonFxn = objMISRep.CommonFxn
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)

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

        ' =================== Load Variables ======================================================================
        strYValueDivisor = "1"
        strSpecialSelCriteria = ""
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        strAgentCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~54"))
        ' ------------------------------------------------------------

        ' ------- Check If Detailed Or Summary -----------------------
        blnPrintDetail = Val(arrParamString(38)) > 5
        intSummary = Val(arrParamString(38))
        ' ------------------------------------------------------------

        ' ---- Populate Include --------------------------------------
        Me.blnShowCustComm = Val(arrParamString(61)) > 0
        Me.blnShowVendorComm = Val(arrParamString(62)) > 0
        Me.blnShowContribution = Val(arrParamString(63)) > 0
        Me.blnShowVariance = Val(arrParamString(64)) > 0
        Me.blnShowAgentComm = Val(arrParamString(65)) > 0
        Me.bIncludeOthers = Val(arrParamString(66)) > 0

        strInclude = ""
        strInclude = IIf(blnShowAgentComm, strAgentCaption, "")
        strInclude &= IIf(blnShowCustComm, IIf(strInclude <> "", " + ", "") & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~36")), "")
        strInclude &= IIf(blnShowVendorComm, IIf(strInclude <> "", " + ", "") & "Vendor", "")
        ' ------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------

        ' -- Set Lead Time -------------------------------------------------
        intLeadTime = 7
        ' ------------------------------------------------------------------
        blnAgentCommission = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~95")) > 0
        ' =========================================================================================================
    End Sub
    Public Sub GenerateMISReport()
        Dim strQry, strValue As String
        blnCommissionDaysSetting = CommonFxn.GetValidationValue(107) > 0
        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            If blnPrintDetail Then
            Else
                dtCol = dtTemp.DefaultView.ToTable(True, "YDateStart", "YDateEnd")
                dtCol.DefaultView.Sort = "YDateStart ASC"
                dtCol = dtCol.DefaultView.ToTable()
            End If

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
        If blnPrintDetail Then
            GenerateDetail(MISReportFx.OpenMode)
        Else : GenerateSummary(MISReportFx.OpenMode) ' Commission Periodic Comparison 
        End If

        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Build Query "
    Public Function GenerateQuery() As String
        Dim strDateField, strWhere, strYValue, strSelQuery, strView, strYValueAgent, strWhereDate, strWhereDateAgent As String
        Dim strAgentCol, strCustCol, strVenCol As String
        strWhere = "" : strDateField = "" : strYValue = "" : strSelQuery = "" : strView = "" : strYValueAgent = "" : strWhereDate = "" : strWhereDateAgent = ""
        strAgentCol = "" : strCustCol = "" : strVenCol = ""
        Dim TaxStatus As Boolean = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
        ' -- PO Types ------------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) = 1 Then
                strWhere &= " And Convert(int, POHdr.POType) <= 1 "
            Else
                strWhere &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strWhere &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strWhere &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ------------------------------------------------------------------

        '' Currency
        If Val(arrParamString(26)) = 2 Then
            strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
        Else
            strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        End If
        strColumnCaptionForValue &= "Value in " & strRepCurrSymbol
        'strYValueDivisor = " (" & IIf(Val(arrParamString(26)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)") _
        '      & " / Convert(float," & Format(1000, "0") & ") ) "

        strYValueDivisor = IIf(Val(arrParamString(26)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)")


        ' -- Compute Commission Amount -------------------------------------
        strYValue = "0"
        ' If Vendor Commission
        If blnShowVendorComm Then strYValue &= " + (Case When ISNULL(POItemHdr.VendorComAmtType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionVendorPage) / 100) Else POItemHdr.CommissionVendorPage End * " & strYValueDivisor & ")"
        ' If Customer Commission OR None
        'If Val(arrParamString(61)) = 1 OrElse Val(arrParamString(62)) = 0 Then strYValue &= " + ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionCustomerPage) / 100)"
        If blnShowCustComm Then strYValue &= " + (Case When ISNULL(POItemHdr.CustomerComAmtType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionCustomerPage) / 100) Else POItemHdr.CommissionCustomerPage End * " & strYValueDivisor & ")"

        Dim blnAgentCommission = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~95")) > 0
        If blnAgentCommission AndAlso blnShowAgentComm Then strYValueAgent = " + (Case When ISNULL(POItemHdr.AgentCommType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionAgentPage) / 100) Else POItemHdr.CommissionAgentPage End * " & strYValueDivisor & ")"

        strAgentCol = "(Case When ISNULL(POItemHdr.AgentCommType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionAgentPage) / 100) Else POItemHdr.CommissionAgentPage End * " & strYValueDivisor & ")"
        strCustCol = "(Case When ISNULL(POItemHdr.CustomerComAmtType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionCustomerPage) / 100) Else POItemHdr.CommissionCustomerPage End * " & strYValueDivisor & ")"
        strVenCol = "(Case When ISNULL(POItemHdr.VendorComAmtType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionVendorPage) / 100) Else POItemHdr.CommissionVendorPage End * " & strYValueDivisor & ")"
        ' ------------------------------------------------------------------

        ' -- Build Formula for Value ---------------------------------------
        strValueFormat = "##,##0.00;(##,###.00)"

        If blnCommissionDaysSetting Then   'If Commission Days applicable (60 for Commission And 30 for LC) - Apparel Sourcing Bangladesh
            strYValue = " (" & strYValue & ") "
            strYValueAgent = " (0" & strYValueAgent & ") "
        Else
            strYValue = " (" & strYValue & strYValueAgent & ") "
        End If


        ' -- Select Period ------------------------------------------------
        If Val(arrParamString(24)) = 1 Then
            strDateField = "POHdr.ReciptDate"
        ElseIf Val(arrParamString(24)) = 2 Then
            strDateField = "ISNULL(POItemHdr.ETD, POItemHdr.ConfirmDelDt)"
        Else
            strDateField = "ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)"
        End If

        If blnCommissionDaysSetting Then
            If blnShowVendorComm OrElse blnShowCustComm Then
                strWhereDate = "  DateAdd(dd,ISNULL((Select CommissionProjDays From CompanyMaster),60)," & strDateField & ") >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(dd, ISNULL((Select CommissionProjDays From CompanyMaster),60)-1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            Else
                strWhereDate = " 1 = 2 "
            End If
            If blnAgentCommission AndAlso blnShowAgentComm Then
                strWhereDateAgent = "  DateAdd(dd,ISNULL((Select NumVal1 From GenMst Where pGenRowID = POHdr.PaymentID),30)," & strDateField & ") >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(dd, ISNULL((Select NumVal1 From GenMst Where pGenRowID = POHdr.PaymentID),30)-1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            Else
                strWhereDateAgent = " 1 = 2 "
            End If
        Else
            strWhere &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                        " And DateAdd(dd, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If
        ' -----------------------------------------------------------------

        '' -- Currency Conversion -------------------------------------------
        strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(26)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= " & strDateField & " " & _
            "           Order by ConvDate Desc) "
        '' ------------------------------------------------------------------

        ' -- Columnar Data Caption -----------------------------------------

        If Val(arrParamString(23)) > 10 Then      ' Yearly
            strColumnCaptionForValue &= " for the Year"
        ElseIf Val(arrParamString(23)) = 2 Then           ' Quarterly
            strColumnCaptionForValue &= " for the Quarter"
        ElseIf Val(arrParamString(23)) = 3 Then       ' Weekly
            strColumnCaptionForValue &= " for the Week"
        Else                                        ' Monthly
            strColumnCaptionForValue &= " for the Month"
        End If
        ' ------------------------------------------------------------------

        ' =================== Where Clause ========================================================================
        ' -- Status Filter ------------------------------------------------
        strWhere &= " "
        ' -----------------------------------------------------------------

        ' =================== Build View ==========================================================================
        If blnCommissionDaysSetting Then
            strValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
           & " ##AddDays##" & strDateField & "), " & Val(arrParamString(23)) & ", ##TYPE##)"
        Else
            strValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
           & " " & strDateField & ", " & Val(arrParamString(23)) & ", ##TYPE##)"
        End If


        strView = "SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd, POItemHdr.pRowID, "

        If blnPrintDetail Then

            strView &= " 4 As RecType, POItemHdr.pRowID As RowID, " & _
                " POItemHdr.pRowID As POItemHdrID, POItemHdr.PoID, POItemHdr.CommissionCustomerPage, POItemHdr.CommissionVendorPage, " & _
                " POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price) * " & strYValueDivisor & "  As NetValue, " & _
                IIf(blnCommissionDaysSetting, "ISNULL(POItemHdr.ExtendedDt, POItemHdr.ConfirmDelDt)", "ISNULL(POItemHdr.ETD, POItemHdr.ConfirmDelDt)") & " As LatestDelDate, " & _
                " POHdr.ReciptDate, " & _
                " NULL as CommDate, Null As DueDate, " & _
                " Null As FCRDate, POItemHdr.Status, POItemHdr.Qty, "

            If blnCommissionDaysSetting Then
                strView &= " Case When " & strWhereDate & " Then ( Case When ISNULL(POItemHdr.CustomerComAmtType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionCustomerPage) / 100) Else POItemHdr.CommissionCustomerPage End * " & strYValueDivisor & ") Else 0 End As CommissionCustomer, "
                strView &= " Case When " & strWhereDate & " Then ( Case When ISNULL(POItemHdr.VendorComAmtType ,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionVendorPage) / 100) Else POItemHdr.CommissionVendorPage End * " & strYValueDivisor & ") Else 0 End As CommissionVendor, "
            Else

                strView &= " ( Case When ISNULL(POItemHdr.CustomerComAmtType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionCustomerPage) / 100) Else POItemHdr.CommissionCustomerPage End * " & strYValueDivisor & ") As CommissionCustomer, "
                strView &= " ( Case When ISNULL(POItemHdr.VendorComAmtType ,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionVendorPage) / 100) Else POItemHdr.CommissionVendorPage End * " & strYValueDivisor & ") As CommissionVendor, "
            End If

            If blnCommissionDaysSetting Then
                strView &= " Case When " & strWhereDateAgent & " Then ((Case When ISNULL(POItemHdr.AgentCommType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionAgentPage) / 100) Else POItemHdr.CommissionAgentPage End) * " & strYValueDivisor & ") Else 0 End As CommissionAgent, "
            Else
                strView &= " ((Case When ISNULL(POItemHdr.AgentCommType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionAgentPage) / 100) Else POItemHdr.CommissionAgentPage End) * " & strYValueDivisor & ") As CommissionAgent, "
            End If

            strView &= " PONo = (CASE WHEN ISNULL(POHdr.BuyerPONo,'') <> '' THEN POHdr.BuyerPONo ELSE POHdr.IIPONo END), " & _
                " ItemNo = (CASE WHEN ISNULL(POItemHdr.CustomerItemRef,'') <> '' THEN POItemHdr.CustomerItemRef ELSE ItemMst.IntroCode END),   " & _
                " ISNULL(Cust.DisplayName,'') As Customer,  ISNULL(Ven.DisplayName,'') As Vendor,  ISNULL(thQR.TeamDescr,'') As Team,    " & _
                " RefNo = (CASE WHEN ISNULL(POHdr.BuyerPONo,'') <> '' THEN POHdr.BuyerPONo ELSE POHdr.IIPONo END), " & _
                " StatusDs = (Case Convert(int,POHdr.Status) When 50 Then 'Cancelled' When 65 Then 'Closed' When 20 Then 'On Hold' When 70 Then 'Approved' Else 'In-Progress' End), "
            '" ISNULL((Select Count(*) From QRPOItemdtl QRItem " & _
            '"       INNER JOIN QRFeedbackhdr QRHDR ON QRItem.QRHdrID=QRHDR.pRowID" & _
            '"       INNER JOIN POItemDtl ON POItemDtl.POItemHdrID = POItemHdr.pRowID			" & _
            '"       Where QRHDR.ActivityID='SYS0000003' And QRItem.POItemDtlRowID=POItemDtl.pRowID),0) As IsInspectionDone, /*RecType 3*/" & _
            '" IsInvoiceMade = ISNULL((Select Count(*) From InvoicePODtl InvDtl Inner Join InvoiceHdr InvHdr ON InvHdr.pRowID = InvDtl.InvHdrID Where InvDtl.POItemHdrID = POItemHdr.pRowID And CONVERT(int,InvHdr.Status) < 50 And CONVERT(int,POItemHdr.Status) < 65 And (POItemHdr.Qty-InvDtl.ShippedQty) > 0),0),/*RecType 1*/" & _
            '" IsDNGenerated = ISNULL((Select Count(*) From InvoicePODtl InvDtl Inner Join InvoiceHdr InvHdr ON InvHdr.pRowID = InvDtl.InvHdrID Where InvDtl.POItemHdrID = POItemHdr.pRowID And CONVERT(int,InvHdr.Status) < 50 AND InvHdr.pRowID NOT IN (SELECT InvHdr.pRowID FROM DNDtl WHERE DNDtl.InvHdrId = InvHdr.pRowID)),0), /*RecType 5*/"
        End If

        'strView &= " (" & strYValue & ") As YValue1 " & _
        strView &= " (##strYValue##) As YValue1, ##CustomerComm## As CustomerComm, ##VendorComm## As VendorComm, ##AgentComm## As AgentComm " & _
            " From POHdr " & _
            " INNER JOIN POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
            " " & strJoinON

        If blnPrintDetail Then
            strView = " " & Replace(Replace(strView, "##AddDays##", "DateAdd(dd,ISNULL((Select CommissionProjDays From CompanyMaster),60),"), "##strYValue##", strYValue)
            strView = Replace(strView, "##CustomerComm##", strCustCol)
            strView = Replace(strView, "##VendorComm##", strVenCol)
            strView = Replace(strView, "##AgentComm##", strAgentCol)
            strView &= " INNER JOIN POItemDtl on POItemDtl.PoItemHdrID = POItemHdr.pRowID " & _
                " INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID " & _
                " INNER JOIN AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " LEFT JOIN TeamHdr thQR ON thQR.pRowID = POHdr.TeamID "
        End If

        strView &= " WHERE 1=1 And CONVERT(int,POItemHdr.Status) Not In ('50','20') And CONVERT(int,POHdr.Status) Not In ('50','20') " & _
            " And " & _
            IIf(blnShowCustComm, "ISNULL(POItemHdr.CommissionCustomerPage,0)", "0") & " + " & _
            IIf(blnShowVendorComm, "ISNULL(POItemHdr.CommissionVendorPage,0)", "0") & " + " & _
            IIf(blnAgentCommission AndAlso blnShowAgentComm, "ISNULL(POItemHdr.CommissionAgentPage,0)", "0") & _
            " > 0 " & _
            strWhere

        If blnPrintDetail AndAlso blnCommissionDaysSetting Then
            strView &= " And ((" & strWhereDate & ") Or (" & strWhereDateAgent & "))"
        End If
        strView &= strAddOnWhere
        ' =========================================================================================================

        If blnPrintDetail Then Return strView

        ' =================== Compress Data =======================================================================
        If blnShowVariance Then strSelQuery = "Select tbl2.* From ("

        strSelQuery &= "SELECT tbl1.GroupID1, tbl1.GroupName1, tbl1.GroupID2, tbl1.GroupName2, tbl1.GroupID3, tbl1.GroupName3, " & _
             "      tbl1.YDateStart, tbl1.YDateEnd, SUM(tbl1.YValue1) As YValue1, Dense_Rank() Over(Order by tbl1.YDateStart) As [Rank], " & _
             "      Sum(tbl1.CustomerComm) As CustomerComm, SUM(tbl1.VendorComm) As VendorComm, SUM(tbl1.AgentComm) As AgentComm " & _
             " FROM (" & _
             " " & Replace(Replace(strView & IIf(Trim(strWhereDate) <> "", " And " & strWhereDate, ""), "##AddDays##", "DateAdd(dd,ISNULL((Select CommissionProjDays From CompanyMaster),60),"), "##strYValue##", strYValue)
        strSelQuery = Replace(strSelQuery, "##CustomerComm##", strCustCol)
        strSelQuery = Replace(strSelQuery, "##VendorComm##", strVenCol)
        strSelQuery = Replace(strSelQuery, "##AgentComm##", "0")

        If blnCommissionDaysSetting AndAlso blnAgentCommission AndAlso blnShowAgentComm Then
            strSelQuery &= " " & _
                " Union "
            strSelQuery &= Replace(Replace(Replace(strView, "##CustomerComm##", "0"), "##VendorComm##", "0"), "##AgentComm##", strAgentCol)
            strSelQuery = " " & Replace(Replace(strSelQuery & " And " & strWhereDateAgent, "##AddDays##", "DateAdd(dd,ISNULL((Select NumVal1 From GenMst Where pGenRowID = POHdr.PaymentID),30),"), "##strYValue##", strYValueAgent) & " "

        End If

        strSelQuery &= ")  tbl1 " & _
             " GROUP BY tbl1.GroupID1, tbl1.GroupName1, tbl1.GroupID2, tbl1.GroupName2, tbl1.GroupID3, tbl1.GroupName3, tbl1.YDateStart, tbl1.YDateEnd  "
        If Not blnShowVariance AndAlso intTopN < 1 Then
            strSelQuery &= " ORDER BY tbl1.GroupName1, tbl1.GroupName2, tbl1.GroupName3, tbl1.YDateStart, tbl1.YDateEnd "
        ElseIf blnShowVariance Then
            strSelQuery &= "	) tbl2" & _
                " Where(tbl2.[Rank] < 3)" & _
                " ORDER BY tbl2.GroupName1, tbl2.GroupName2, tbl2.GroupName3, tbl2.YDateStart, tbl2.YDateEnd"
        End If

        ' =========================================================================================================

        If intTopN > 0 Then
            strSelQuery = "" & _
                " Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, " & _
                "   " & IIf(bIncludeOthers, "Case When Dense_Rank() Over(partition by tbl.GroupName1, tbl.GroupName2 Order by tTot.TotalValue desc, tbl.GroupName3) > " & intTopN & " Then '[Others]' Else tbl.GroupName3 End", "tbl.GroupName3") & " As GroupName3, " & _
                "   tbl.YDateStart, tbl.YDateEnd, tbl.CustomerComm, tbl.AgentComm, tbl.VendorComm, " & _
                "   tbl.YValue1 As YValue1, tbl.[Rank] " & IIf(bIncludeOthers AndAlso False, ", Dense_Rank() Over(partition by tbl.GroupName1, tbl.GroupName2 Order by tTot.TotalValue desc, tbl.GroupName3) As Rank1, tTot.TotalValue ", "") & _
                " From (" & strSelQuery & " ) tbl " & _
                " INNER JOIN " & _
                " ( " & _
                "   Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, SUM(tbl.YValue1) As TotalValue " & _
                "   From ( " & strSelQuery & " ) tbl " & _
                "   Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3 " & _
                " ) tTot ON tTot.GroupID1 = tbl.GroupID1 AND tTot.GroupID2 = tbl.GroupID2 AND tTot.GroupID3 = tbl.GroupID3 " & _
                " ORDER BY GroupName1, GroupName2, TotalValue desc,GroupName3, YDateStart, YDateEnd"
        End If

        Return strSelQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- PO Level -----------------------------------------------------
        If Trim(arrParamString(25)) <> "" Then
            strSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(25)) & "' "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Level: " & MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(25)) & "' ", "MainDescr")
        End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product Sub-Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Composition
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Ship Via
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(107))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(108))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))

        ' Factory
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID2", arrParamString(111))
        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#Region " Summary & Statistics "
    Public Sub FormatReportColumn024(ByVal intMode As Integer)
        Dim intCol, intCol2, iColCount As Integer
        Dim strValue, strRow3, strColumnHeading As String
        Dim dtSome1, dtSome2 As Date
        Dim TaxStatus As Boolean = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
        '--- Make Column Heading ------------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strValue = "Commission Value " & "(" & Trim(strInclude) & " Commission)"
        '------------------------------------------------------------------

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "<big>" & strValue & "</big></td>")
        'If TaxStatus = True Then
        '    MISReportFx.PutValue(intMode, "<td width='60%' colspan='" & Format(dtCol.Rows.Count + 3, "0") & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        'Else
        MISReportFx.PutValue(intMode, "<td width='60%' colspan='" & Format((dtCol.Rows.Count + 1) * (IIf(blnShowContribution, 2, 1) + IIf(blnShowCustComm AndAlso intSummary = 1, 1, 0) + IIf(blnShowVendorComm AndAlso intSummary = 1, 1, 0) + IIf(blnShowAgentComm AndAlso intSummary = 1, 1, 0)) + IIf(blnShowVariance, 1, 0), "0") & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        'End If
        MISReportFx.PutValue(intMode, "</tr>")

        ' Row 2
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td rowspan='" & 1 + (IIf(intSummary = 1, 1, 0)) & "' colspan='3' width='40%' align=center valign=middle class='Header silver BorderLeftSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")
        For intCol = 0 To dtCol.Rows.Count
            If intCol < dtCol.Rows.Count Then
                dtSome1 = CDate(dtCol.Rows(intCol).Item("YDateStart"))
                dtSome2 = CDate(dtCol.Rows(intCol).Item("YDateEnd"))
                If Val(arrParamString(23)) = 3 Then     '' Weekly
                    strValue = dtSome1.ToString("d-MMM-yy") & " to " & dtSome2.ToString("d-MMM-yy")
                Else
                    strValue = dtSome1.ToString("MMM")
                    If dtSome1.Year <> dtSome2.Year Then strValue &= " " & dtSome1.ToString("yyyy")
                    If dtSome1.Month <> dtSome2.Month Then strValue &= " to " & dtSome2.ToString("MMM")
                    strValue &= " " & dtSome2.ToString("yyyy")
                End If
                MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='" & IIf(blnShowContribution, 2, 1) + IIf(blnShowCustComm AndAlso intSummary = 1, 1, 0) + IIf(blnShowVendorComm AndAlso intSummary = 1, 1, 0) + IIf(blnShowAgentComm AndAlso intSummary = 1, 1, 0) & "' class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                MISReportFx.PutValue(intMode, strValue & "</td>")
            Else
                'If TaxStatus = True Then
                '    strValue = "Tax Amount"
                '    MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                '    MISReportFx.PutValue(intMode, strValue & "</td>")
                '    strValue = "Net Amount"
                '    MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                '    MISReportFx.PutValue(intMode, strValue & "</td>")
                'End If
                If blnShowVariance AndAlso intCol > 1 Then
                    MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='" & IIf(blnShowContribution, 2, 1) & "' class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>Variance</td>")
                Else
                    strValue = "Total"
                    MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='" & IIf(blnShowContribution, 2, 1) + IIf(blnShowCustComm AndAlso intSummary = 1, 1, 0) + IIf(blnShowVendorComm AndAlso intSummary = 1, 1, 0) + IIf(blnShowAgentComm AndAlso intSummary = 1, 1, 0) & "' class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>")
                    MISReportFx.PutValue(intMode, strValue & "</td>")
                End If
            End If
        Next

        MISReportFx.PutValue(intMode, "</tr>")

        'Row 3
        If intSummary = 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            For intCol = 0 To dtCol.Rows.Count
                If intCol < dtCol.Rows.Count Then
                    If blnShowAgentComm AndAlso intSummary = 1 Then
                        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                        MISReportFx.PutValue(intMode, strAgentCaption & "</td>")
                    End If
                    If blnShowCustComm AndAlso intSummary = 1 Then
                        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                        MISReportFx.PutValue(intMode, "Customer</td>")
                    End If
                    If blnShowVendorComm AndAlso intSummary = 1 Then
                        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                        MISReportFx.PutValue(intMode, "Vendor</td>")
                    End If

                    MISReportFx.PutValue(intMode, "<td align=center colspan='" & IIf(blnShowContribution, 2, 1) & "' valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                    MISReportFx.PutValue(intMode, "Total</td>")
                Else
                    If blnShowVariance AndAlso intCol > 1 Then
                        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>Amount</td>")
                        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>%</td>")
                    Else
                        If blnShowAgentComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                            MISReportFx.PutValue(intMode, strAgentCaption & "</td>")
                        End If
                        If blnShowCustComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                            MISReportFx.PutValue(intMode, "Customer</td>")
                        End If
                        If blnShowVendorComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                            MISReportFx.PutValue(intMode, "Vendor</td>")
                        End If
                        strValue = "Total"
                        MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='" & IIf(blnShowContribution, 2, 1) & "' class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>")
                        MISReportFx.PutValue(intMode, strValue & "</td>")
                    End If
                End If
            Next

            MISReportFx.PutValue(intMode, "</tr>")
        End If

    End Sub
    Private Sub GenerateSummary(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor, strGroupString As String
        Dim dblCommValue(), dblT2CommValue(), dblT1CommValue(), dblGCommValue(), dblHTCommValue, dblTaxAmount, dblNetAmount As Double
        Dim dblAgentComm(), dblT2AgentComm(), dblT1AgentComm(), dblGAgentComm(), dblHTAgentComm As Double
        Dim dblCustComm(), dblT2CustComm(), dblT1CustComm(), dblGCustComm(), dblHTCustComm As Double
        Dim dblVenComm(), dblT2VenComm(), dblT1VenComm(), dblGVenComm(), dblHTVenComm As Double
        Dim dblHGCommValue, dblHT2CommValue, dblHT1CommValue, dblVal, dblPage As Double
        Dim dblHGAgentComm, dblHT2AgentComm, dblHT1AgentComm As Double
        Dim dblHGCustComm, dblHT2CustComm, dblHT1CustComm As Double
        Dim dblHGVenComm, dblHT2VenComm, dblHT1VenComm As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim TaxStatus As Boolean = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
        Dim drCol() As DataRow
        '----------------------------------------------------------

        FormatReportColumn024(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='7' valign='middle' style='font-weight: bold; font-size: x-small; color: black; font-family: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : ReDim dblGCommValue(dtCol.Rows.Count - 1)
        ReDim dblGAgentComm(dtCol.Rows.Count - 1)
        ReDim dblGCustComm(dtCol.Rows.Count - 1)
        ReDim dblGVenComm(dtCol.Rows.Count - 1)
        'dblGCommValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", "1=1")

        For k = 0 To dtCol.Rows.Count - 1
            strValue = " YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
            dblGCommValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", strValue)
            dblHGCommValue += dblGCommValue(k)

            dblGAgentComm(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(AgentComm)", strValue)
            dblHGAgentComm += dblGAgentComm(k)

            dblGCustComm(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(CustomerComm)", strValue)
            dblHGCustComm += dblGCustComm(k)

            dblGVenComm(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(VendorComm)", strValue)
            dblHGVenComm += dblGVenComm(k)
        Next

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblHT1CommValue = 0 : ReDim dblT1CommValue(dtCol.Rows.Count - 1)
            intGroup2Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "'").Length

            For k = 0 To dtCol.Rows.Count - 1
                strValue = " GroupID1 = '" & strGroupID1 & "' " _
                    & " AND YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                    & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
                dblT1CommValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", strValue)
                dblHT1CommValue += dblT1CommValue(k)
            Next

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblHT2CommValue = 0 : ReDim dblT2CommValue(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                For k = 0 To dtCol.Rows.Count - 1
                    strValue = " GroupID1 = '" & strGroupID1 & "' AND GroupID2 = '" & strGroupID2 & "' " _
                        & " AND YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                        & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
                    dblT2CommValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", strValue)
                    dblHT2CommValue += dblT2CommValue(k)
                Next

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    If Not bIncludeOthers Then
                        If intTopN > 0 And intT2Count >= intTopN Then
                            i += 1 : Continue While
                        End If
                    End If
                    ' ---- Get Values into Variables ------------------------------------------
                    dblHTCommValue = 0 : ReDim dblCommValue(dtCol.Rows.Count - 1)
                    dblHTAgentComm = 0 : ReDim dblAgentComm(dtCol.Rows.Count - 1)
                    dblHTCustComm = 0 : ReDim dblCustComm(dtCol.Rows.Count - 1)
                    dblHTVenComm = 0 : ReDim dblVenComm(dtCol.Rows.Count - 1)
                    'For k = 0 To dtCol.Rows.Count - 1
                    If strGroupName3 = "[Others]" Then
                        For k = 0 To dtCol.Rows.Count - 1
                            drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                                                       & " And GroupID2 = '" & strGroupID2 & "' " _
                                                       & " And GroupName3 = '[Others]' " _
                                                       & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                                                       & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                            For b = 0 To drCol.Length - 1
                                dblCommValue(k) += drCol(b).Item("YValue1")
                                dblHTCommValue += drCol(b).Item("YValue1")

                                dblAgentComm(k) += drCol(b).Item("AgentComm")
                                dblHTAgentComm += drCol(b).Item("AgentComm")

                                dblCustComm(k) += drCol(b).Item("CustomerComm")
                                dblHTCustComm += drCol(b).Item("CustomerComm")

                                dblVenComm(k) += drCol(b).Item("VendorComm")
                                dblHTVenComm += drCol(b).Item("VendorComm")
                            Next
                        Next
                        strGroupID3 = "0000000000"
                    Else
                        For k = 0 To dtCol.Rows.Count - 1
                            drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                                & " And GroupID2 = '" & strGroupID2 & "' " _
                                & " And GroupID3 = '" & strGroupID3 & "' " _
                                & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                                & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                            If drCol.Length > 0 Then
                                dblCommValue(k) = drCol(0).Item("YValue1")
                                'dblT2CommValue(k) += drCol(0).Item("YValue1")
                                'dblT1CommValue(k) += drCol(0).Item("YValue1")
                                'dblGCommValue(k) += drCol(0).Item("YValue1")
                                dblHTCommValue += drCol(0).Item("YValue1")

                                dblAgentComm(k) = drCol(0).Item("AgentComm")
                                dblHTAgentComm += drCol(0).Item("AgentComm")

                                dblCustComm(k) = drCol(0).Item("CustomerComm")
                                dblHTCustComm += drCol(0).Item("CustomerComm")

                                dblVenComm(k) = drCol(0).Item("VendorComm")
                                dblHTVenComm += drCol(0).Item("VendorComm")
                            End If
                        Next
                    End If
                    'Next
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(intMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(intMode, "<td align='left' colspan='" & (dtCol.Rows.Count + 1) * IIf(blnShowContribution, 2, 1) + IIf(blnShowVariance, 1, 0) & "' valign='top' class='BorderRightSilver " & " BorderTopSilver questext2 Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                        'If TaxStatus Then
                        '    MISReportFx.PutValue(intMode, "<td align='left' colspan='" & dtCol.Rows.Count + 3 & "' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                        'Else
                        MISReportFx.PutValue(intMode, "<td align='left' colspan='" & (dtCol.Rows.Count + 1) * IIf(blnShowContribution, 2, 1) + IIf(blnShowVariance, 1, 0) & "' valign='top' class='BorderRightSilver " & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                        'End If

                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & IIf(intTopN > 0 AndAlso strGroupName3 = "[Others]", GetGroupID3(dtTemp, strGroupID1, strGroupID2, strGroupName3), strGroupID3) & "~" & strGroupName3)
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        If blnShowAgentComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblAgentComm(k) > 0, Format(dblAgentComm(k), strValueFormat), "&nbsp;") & "</a></td>")
                        End If
                        If blnShowCustComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblCustComm(k) > 0, Format(dblCustComm(k), strValueFormat), "&nbsp;") & "</a></td>")
                        End If
                        If blnShowVendorComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblVenComm(k) > 0, Format(dblVenComm(k), strValueFormat), "&nbsp;") & "</a></td>")
                        End If
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblCommValue(k) > 0, Format(dblCommValue(k), strValueFormat), "&nbsp;") & "</a></td>")

                        dblVal = IIf(intGroup3Count > 1, dblT2CommValue(k), IIf(intGroup2Count > 1, dblT1CommValue(k), dblGCommValue(k)))
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblCommValue(k) * 100) / dblVal
                        If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
                    Next
                    strAnchor = GetAnchorString(strGroupString)

                    'If TaxStatus Then
                    '    dblTaxAmount = dtTemp.Rows(i).Item("TaxAmount")
                    '    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblTaxAmount > 0, Format(dblTaxAmount, strValueFormat), "&nbsp;") & "</a></td>")
                    '    dblNetAmount = dtTemp.Rows(i).Item("NetAmount")
                    '    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblNetAmount > 0, Format(dblNetAmount, strValueFormat), "&nbsp;") & "</a></td>")
                    'End If

                    If blnShowVariance AndAlso dblCommValue.Length > 1 Then
                        ' Variance
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & IIf(blnShowContribution, " BorderRight", " BorderRightSilver") & "  questext2'>" & strAnchor & "" & IIf(dblHTCommValue > 0, Format(dblCommValue(dblCommValue.Length - 1) - dblCommValue(dblCommValue.Length - 2), strValueFormat), "&nbsp;") & "</a></td>")
                        If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblCommValue(dblCommValue.Length - 2) > 0, Format((dblCommValue(dblCommValue.Length - 1) - dblCommValue(dblCommValue.Length - 2)) / dblCommValue(dblCommValue.Length - 2) * 100, strValueFormat) & "%", "&nbsp;") & "</a></td>")
                    Else
                        If blnShowAgentComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & IIf(blnShowContribution, " BorderRight", " BorderRightSilver") & " questext2'>" & strAnchor & "" & IIf(dblHTAgentComm > 0, Format(dblHTAgentComm, strValueFormat), "&nbsp;") & "</a></td>")
                        End If
                        If blnShowCustComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & IIf(blnShowContribution, " BorderRight", " BorderRightSilver") & " questext2'>" & strAnchor & "" & IIf(dblHTCustComm > 0, Format(dblHTCustComm, strValueFormat), "&nbsp;") & "</a></td>")
                        End If
                        If blnShowVendorComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & IIf(blnShowContribution, " BorderRight", " BorderRightSilver") & " questext2'>" & strAnchor & "" & IIf(dblHTVenComm > 0, Format(dblHTVenComm, strValueFormat), "&nbsp;") & "</a></td>")
                        End If

                        ' Total
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & IIf(blnShowContribution, " BorderRight", " BorderRightSilver") & " questext2'>" & strAnchor & "" & IIf(dblHTCommValue > 0, Format(dblHTCommValue, strValueFormat), "&nbsp;") & "</a></td>")

                        dblVal = IIf(intGroup3Count > 1, dblHT2CommValue, IIf(intGroup2Count > 1, dblHT1CommValue, dblHGCommValue))
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblHTCommValue * 100) / dblVal
                        If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblPage > 0, Format(dblPage, "##,##0.00;(##,##0.00)") & "%", "&nbsp;") & "</a></td>")

                        End If

                        'MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & IIf(blnShowContribution, " BorderRight", " BorderRightSilver") & " questext2'>" & strAnchor & "" & IIf(dblHTCommValue > 0, Format(dblHTCommValue, strValueFormat), "&nbsp;") & "</a></td>")

                        'dblVal = IIf(intGroup3Count > 1, dblHT2CommValue, IIf(intGroup2Count > 1, dblHT1CommValue, dblHGCommValue))
                        'dblPage = 0 : If dblVal > 0 Then dblPage = (dblHTCommValue * 100) / dblVal
                        'If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblPage > 0, Format(dblPage, "##,##0.00;(##,##0.00)") & "%", "&nbsp;") & "</a></td>")

                        MISReportFx.PutValue(intMode, "</tr>")
                        ' -------------------------------------------------------------------------

                        ' ---- Skip Records -------------------------------------------------------
                        Do While i < dtTemp.Rows.Count             ' Detail Loop
                            If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do
                            i += 1
                        Loop
                        intT2Count += 1
                        ' -------------------------------------------------------------------------
                End While       ' Detail Loop
                '' ---- Print Group 2 Footer - Totals --------------------------------------
                'dblT0CommValue = 0
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        If blnShowAgentComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2AgentComm(k) > 0, Format(dblT2AgentComm(k), strValueFormat), "&nbsp;") & "</a></td>")
                        End If
                        If blnShowCustComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2CustComm(k) > 0, Format(dblT2CustComm(k), strValueFormat), "&nbsp;") & "</a></td>")
                        End If
                        If blnShowVendorComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2VenComm(k) > 0, Format(dblT2VenComm(k), strValueFormat), "&nbsp;") & "</a></td>")
                        End If

                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2CommValue(k) > 0, Format(dblT2CommValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                        'If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2CommValue(k) > 0, Format(dblT2CommValue(k) / (dblT1CommValue(k) * 100), strValueFormat), "&nbsp;") & "</a></td>")
                        ' dblT0CommValue += dblT2CommValue(k)

                        dblVal = IIf(dblT2CommValue(k) < dblT1CommValue(k), dblT1CommValue(k), dblGCommValue(k))
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2CommValue(k) * 100) / dblVal
                        If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    Next
                    'If TaxStatus Then
                    '    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
                    '    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
                    'End If

                    If blnShowVariance AndAlso dblT2CommValue.Length > 1 Then
                        ' Variance
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, " BorderRight", " BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(1 = 1, Format(dblT2CommValue(dblT2CommValue.Length - 1) - dblT2CommValue(dblT2CommValue.Length - 2), strValueFormat), "&nbsp;") & "</a></td>")
                        If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblT2CommValue(dblT2CommValue.Length - 2) > 0, Format((dblT2CommValue(dblT2CommValue.Length - 1) - dblT2CommValue(dblT2CommValue.Length - 2)) / dblT2CommValue(dblT2CommValue.Length - 2) * 100, strValueFormat) & "%", "&nbsp;") & "</a></td>")
                    Else

                        strAnchor = GetAnchorString(strGroupString)
                        If blnShowAgentComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT2CommValue > 0, Format(dblHT2AgentComm, strValueFormat), "&nbsp;") & "</a></td>")
                        End If
                        If blnShowCustComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT2CustComm > 0, Format(dblHT2CustComm, strValueFormat), "&nbsp;") & "</a></td>")
                        End If
                        If blnShowVendorComm AndAlso intSummary = 1 Then
                            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT2VenComm > 0, Format(dblHT2VenComm, strValueFormat), "&nbsp;") & "</a></td>")
                        End If

                        ' Total
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT2CommValue > 0, Format(dblHT2CommValue, strValueFormat), "&nbsp;") & "</a></td>")

                        dblVal = IIf(dblHT2CommValue < dblHT1CommValue, dblHT1CommValue, dblHGCommValue)
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblHT2CommValue * 100) / dblVal
                        If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0.00;(##,##0.00)") & "%", "&nbsp;") & "</a></td>")

                        End If

                        MISReportFx.PutValue(intMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            'dblT0CommValue = 0
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "Total</a>&nbsp;</td>")

                For k = 0 To dtCol.Rows.Count - 1
                    strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                        & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                        & "|" & strGroupString
                    strAnchor = GetAnchorString(strValue)
                    If blnShowAgentComm AndAlso intSummary = 1 Then
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1AgentComm(k) > 0, Format(dblT1AgentComm(k), strValueFormat), "&nbsp;") & "</a></td>")
                    End If
                    If blnShowCustComm AndAlso intSummary = 1 Then
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1CustComm(k) > 0, Format(dblT1CustComm(k), strValueFormat), "&nbsp;") & "</a></td>")
                    End If
                    If blnShowVendorComm AndAlso intSummary = 1 Then
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1VenComm(k) > 0, Format(dblT1VenComm(k), strValueFormat), "&nbsp;") & "</a></td>")
                    End If
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1CommValue(k) > 0, Format(dblT1CommValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                    'If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1CommValue(k) > 0, Format(dblT1CommValue(k) / (dblGCommValue(k) * 100), strValueFormat), "&nbsp;") & "</a></td>")
                    'dblT0CommValue += dblT1CommValue(k)

                    dblPage = 0 : If dblGCommValue(k) > 0 Then dblPage = (dblT1CommValue(k) * 100) / dblGCommValue(k)
                    If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                Next


                If blnShowVariance AndAlso dblT1CommValue.Length > 1 Then
                    ' Variance
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, " BorderRight", " BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT1CommValue > 0, Format(dblT1CommValue(dblT1CommValue.Length - 1) - dblT1CommValue(dblT1CommValue.Length - 2), strValueFormat), "&nbsp;") & "</a></td>")
                    If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblT1CommValue(dblT1CommValue.Length - 2) > 0, Format((dblT1CommValue(dblT1CommValue.Length - 1) - dblT1CommValue(dblT1CommValue.Length - 2)) / dblT1CommValue(dblT1CommValue.Length - 2) * 100, strValueFormat) & "%", "&nbsp;") & "</a></td>")
                Else
                    strAnchor = GetAnchorString(strGroupString)
                    If blnShowAgentComm AndAlso intSummary = 1 Then
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT1AgentComm > 0, Format(dblHT1AgentComm, strValueFormat), "&nbsp;") & "</a></td>")
                    End If
                    If blnShowCustComm AndAlso intSummary = 1 Then
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT1CustComm > 0, Format(dblHT1CustComm, strValueFormat), "&nbsp;") & "</a></td>")
                    End If
                    If blnShowVendorComm AndAlso intSummary = 1 Then
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT1VenComm > 0, Format(dblHT1VenComm, strValueFormat), "&nbsp;") & "</a></td>")
                    End If

                    ' Total
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT1CommValue > 0, Format(dblHT1CommValue, strValueFormat), "&nbsp;") & "</a></td>")

                    dblPage = 0 : If dblHGCommValue > 0 Then dblPage = (dblHT1CommValue * 100) / dblHGCommValue
                    If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0.00;(##,##0.00)") & "%", "&nbsp;") & "</a></td>")

                End If

                MISReportFx.PutValue(intMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        'dblT0CommValue = 0
        strAnchor = GetAnchorString("", intReportLevel > 2)
        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")
        For k = 0 To dtCol.Rows.Count - 1
            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat)
            strAnchor = GetAnchorString(strValue)
            If blnShowAgentComm AndAlso intSummary = 1 Then
                MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGAgentComm(k) > 0, Format(dblGAgentComm(k), strValueFormat), "&nbsp;") & "<a/></td>")
            End If
            If blnShowCustComm AndAlso intSummary = 1 Then
                MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGCustComm(k) > 0, Format(dblGCustComm(k), strValueFormat), "&nbsp;") & "<a/></td>")
            End If
            If blnShowVendorComm AndAlso intSummary = 1 Then
                MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGVenComm(k) > 0, Format(dblGVenComm(k), strValueFormat), "&nbsp;") & "<a/></td>")
            End If
            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGCommValue(k) > 0, Format(dblGCommValue(k), strValueFormat), "&nbsp;") & "<a/></td>")
            If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")
            'dblT0CommValue += dblGCommValue(k)
        Next

        'If TaxStatus Then
        '    strAnchor = GetAnchorString("")
        '    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
        '    strAnchor = GetAnchorString("")
        '    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
        'End If
        If blnShowVariance AndAlso dblGCommValue.Length > 1 Then
            ' Variance
            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(blnShowContribution, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(1 = 1, Format(dblGCommValue(dblGCommValue.Length - 1) - dblGCommValue(dblGCommValue.Length - 2), strValueFormat), "&nbsp;") & "</a></td>")
            If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblGCommValue(dblGCommValue.Length - 2) > 0, Format((dblGCommValue(dblGCommValue.Length - 1) - dblGCommValue(dblGCommValue.Length - 2)) / dblGCommValue(dblGCommValue.Length - 2) * 100, strValueFormat) & "%", "&nbsp;") & "</a></td>")
        Else
            strAnchor = GetAnchorString("")
            If blnShowAgentComm AndAlso intSummary = 1 Then
                MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(blnShowContribution, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHGAgentComm > 0, Format(dblHGAgentComm, strValueFormat), "&nbsp;") & "</a></td>")
            End If
            If blnShowCustComm AndAlso intSummary = 1 Then
                MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(blnShowContribution, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHGCustComm > 0, Format(dblHGCustComm, strValueFormat), "&nbsp;") & "</a></td>")
            End If
            If blnShowVendorComm AndAlso intSummary = 1 Then
                MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(blnShowContribution, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHGVenComm > 0, Format(dblHGVenComm, strValueFormat), "&nbsp;") & "</a></td>")
            End If

            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(blnShowContribution, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHGCommValue > 0, Format(dblHGCommValue, strValueFormat), "&nbsp;") & "</a></td>")
            If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;</td>")
        End If

        MISReportFx.PutValue(intMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

        ' Create Graph
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart(MISReportFx.RepID, dtTemp, arrParamString, IIf(Not bIncludeOthers, intTopN, 0))
            MISReportFx.PutValue(MISReportFx.OpenMode, chart.GetImageTag())
        End If

    End Sub
    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not Detail Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
            Else : Detail = True
            End If
        End If
        ' -------------------------------------------------------------------------

        ' -- Make String for Qualtiy Calander -------------------------------------
        'If Detail Then
        '    ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~120|24~1|33~|34~|35~|61~1|62~|63~|64~|65~|66~"
        'End If

        If Detail Then ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~" & IIf(Detail, 7, 0)

        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
                     & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
                     & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strDrillParamInfo, False) & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strDrillParamText, False) & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strDrillFullText, False) & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strRowDataString, False) & Chr(34) & ")' >"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
    Private Function GetGroupID3(ByRef dt As DataTable, ByVal GroupID1 As String, ByVal GroupID2 As String, ByVal GroupName3 As String)
        If GroupName3 <> "[Others]" Then Return ""
        Dim dRow() As DataRow = dt.Select("GroupID1 = '" & GroupID1 & "' And GroupID2 = '" & GroupID2 & "' And GroupName3 = '" & GroupName3 & "'")
        Dim sVal, sTemp As String
        For i = 0 To dRow.Length - 1
            sTemp = dRow(i)("GroupID3").ToString()
            sVal &= IIf(InStr(sVal, sTemp) < 1, IIf(Trim(sVal) <> "", ",", "") & sTemp, "")
            dRow(i)("GroupID3") = "0000000000"
        Next
        Return sVal
    End Function
#End Region

#Region " Detail Report "
    Private Sub GenerateDetail(ByVal intMode As Integer)
        ' -- Format Report ----------------------------------------------
        Dim strValue, strDates As String
        Dim i, j, k, intColCount, intT1Count, intT2Count, intT3Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strGroupID4, strGroupName4, sPOString, sItemString, strAnchorDetail, strAnchor As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        Dim dblCommValue(), dblT2CommValue(), dblT1CommValue(), dblGCommValue(), dblT0CommValue As Double
        Dim dblT3Qty, dblT3Amount, dblT3CustComm, dblT3VendorComm, dblT3AgentComm As Double
        Dim dblT2Qty, dblT2Amount, dblT2CustComm, dblT2VendorComm, dblT2AgentComm As Double
        Dim dblT1Qty, dblT1Amount, dblT1CustComm, dblT1VendorComm, dblT1AgentComm As Double
        Dim dblGQty, dblGAmount, dblGCustComm, dblGVendorComm, dblGAgentComm As Double
        Dim drDtl As DataRow

        FormatDetailColumn(intMode, intColCount)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 AndAlso InStr("__6__8__", "_" & Val(intMode) & "_") < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='" & (intColCount + 3) & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0
        Dim dv As DataView
        dv = dtTemp.DefaultView
        dv.RowFilter = "CommissionCustomer + CommissionVendor + CommissionAgent > 0"
        dtTemp = dv.ToTable()

        While i < dtTemp.Rows.Count             ' Group 1 Loop

            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : strGroupID3 = "" : strGroupName3 = "" : strGroupID4 = "" : strGroupName4 = ""
            blnGroup1Printed = False
            dblT1Qty = 0 : dblT1Amount = 0 : dblT1CustComm = 0 : dblT1VendorComm = 0 : intT1Count = 0 : dblT1AgentComm = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do

                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : strGroupID4 = "" : strGroupName4 = ""
                blnGroup2Printed = False
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length
                dblT2Qty = 0 : dblT2Amount = 0 : dblT2CustComm = 0 : dblT2VendorComm = 0 : intT2Count = 0 : dblT2AgentComm = 0

                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While

                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strGroupID4 = "" : strGroupName4 = "" : blnGroup3Printed = False
                    dblT3Qty = 0 : dblT3Amount = 0 : dblT3CustComm = 0 : dblT3VendorComm = 0 : intT3Count = 0 : dblT3AgentComm = 0
                    Do While i < dtTemp.Rows.Count             ' Row IDLoop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        strGroupID4 = Val(dtTemp.Rows(i).Item("RecType")) & "|" & Trim(dtTemp.Rows(i).Item("RowID"))
                        ''strGroupName4 = Trim(dtTemp.Rows(i).Item("ItemNo"))
                        sPOString = "" : sItemString = ""
                        drDtl = dtTemp.Rows(i)
                        If Val(drDtl.Item("RecType")) > 0 Or True Then sPOString = Trim(drDtl.Item("PONo")) : sItemString = Trim(drDtl.Item("ItemNo"))

                        ' ---- Build PO No & Item Ref String --------------------------------------
                        While i < dtTemp.Rows.Count             ' ONE Row ID Loop
                            If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") _
                                Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") _
                                Or strGroupID4 <> Val(dtTemp.Rows(i).Item("RecType")) & "|" & Trim(dtTemp.Rows(i).Item("RowID")) Then Exit While

                            If InStr("|" & Trim(drDtl.Item("PONo")) & "|", sPOString) < 1 Then sPOString &= "|" & Trim(drDtl.Item("PONo")) & "|"
                            If InStr("|" & Trim(drDtl.Item("ItemNo")) & "|", sItemString) < 1 Then sItemString &= "|" & Trim(drDtl.Item("ItemNo")) & "|"
                            i += 1
                        End While
                        sPOString = Replace(Replace(sPOString, "||", ","), "", "")
                        sItemString = Replace(Replace(sItemString, "||", ","), "", "")
                        strGroupName4 = sPOString
                        ' -------------------------------------------------------------------------
                        dblT3Qty += Val(drDtl.Item("Qty"))
                        dblT3Amount += Val(drDtl.Item("NetValue"))
                        dblT3CustComm += Val(drDtl.Item("CommissionCustomer"))
                        dblT3VendorComm += Val(drDtl.Item("CommissionVendor"))
                        dblT3AgentComm += Val(drDtl.Item("CommissionAgent"))

                        dblT2Qty += Val(drDtl.Item("Qty"))
                        dblT2Amount += Val(drDtl.Item("NetValue"))
                        dblT2CustComm += Val(drDtl.Item("CommissionCustomer"))
                        dblT2VendorComm += Val(drDtl.Item("CommissionVendor"))
                        dblT2AgentComm += Val(drDtl.Item("CommissionAgent"))

                        dblT1Qty += Val(drDtl.Item("Qty"))
                        dblT1Amount += Val(drDtl.Item("NetValue"))
                        dblT1CustComm += Val(drDtl.Item("CommissionCustomer"))
                        dblT1VendorComm += Val(drDtl.Item("CommissionVendor"))
                        dblT1AgentComm += Val(drDtl.Item("CommissionAgent"))

                        dblGQty += Val(drDtl.Item("Qty"))
                        dblGAmount += Val(drDtl.Item("NetValue"))
                        dblGCustComm += Val(drDtl.Item("CommissionCustomer"))
                        dblGVendorComm += Val(drDtl.Item("CommissionVendor"))
                        dblGAgentComm += Val(drDtl.Item("CommissionAgent"))

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                            MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(intMode, "<td colspan='4' width='30%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan ='" & intColCount & "' class='BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupID2) <> "" And Not blnGroup2Printed Then
                            MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='3' width='28%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top'  colspan ='" & intColCount & "' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header3 -----------------------------------------------
                        If Trim(strGroupID3) <> "" And Not blnGroup3Printed Then
                            MISReportFx.PutValue(intMode, "<tr>")
                            MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderLeftSilver BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='2' width='26%' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Trim(strGroupName3) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan ='" & intColCount & "' class='BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup3Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Details ------------------------------------------------------
                        MISReportFx.PutValue(intMode, "<tr>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='24%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(strGroupName4) & "</a>&nbsp;</td>")

                        strAnchorDetail = GetDetailAnchor(0, "POI", Trim(drDtl.Item("RowID")), Trim(drDtl.Item("POID")), "", "")

                        MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("RefNo")) & "</a>&nbsp;</td>")

                        strAnchorDetail = GetDetailAnchor(0, "BPO", Trim(drDtl.Item("POID")), "", "", "")

                        MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(sItemString) & "</a>&nbsp;</td>")

                        strAnchorDetail = ""
                        If Not IsHierachy(1) Then MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("Customer")) & "</a>&nbsp;</td>")
                        If Not IsHierachy(11) Then MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("Vendor")) & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("Team")) & "</a>&nbsp;</td>")

                        MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Format(Val(drDtl.Item("Qty")), "##,##0") & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Format(Val(drDtl.Item("NetValue")), strValueFormat) & "</a>&nbsp;</td>")

                        'strAnchorDetail = GetDetailAnchor(Val(drDtl.Item("RecType")), "", Trim(drDtl.Item("RowID")), Trim(drDtl.Item("POID")), Trim(drDtl.Item("InvHdrID")), Trim(drDtl.Item("DNHdrID")))
                        If blnAgentCommission AndAlso blnShowAgentComm Then MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Format(Val(drDtl.Item("CommissionAgent")), strValueFormat) & "</a>&nbsp;</td>")
                        If blnShowCustComm Then MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Format(Val(drDtl.Item("CommissionCustomer")), strValueFormat) & "</a>&nbsp;</td>")
                        If blnShowVendorComm Then MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Format(Val(drDtl.Item("CommissionVendor")), strValueFormat) & "</a>&nbsp;</td>")


                        strAnchorDetail = ""
                        strDates = CommonFxn.DateCheck.DateToString(drDtl.Item("LatestDelDate"))
                        MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & strDates & "</a>&nbsp;</td>")

                        'strDates = IIf(Val(drDtl.Item("IsDNGenerated")) > 0, CommonFxn.DateCheck.DateToString(drDtl.Item("FCRDate")), "")
                        'MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & strDates & "</a>&nbsp;</td>")

                        'strDates = CommonFxn.DateCheck.DateToString(drDtl.Item("CommDate"))
                        'MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & strDates & "</a>&nbsp;</td>")

                        'strDates = CommonFxn.DateCheck.DateToString(drDtl.Item("DueDate"))
                        'MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & strDates & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRightSilver questext2'>" & strAnchorDetail & Trim(drDtl.Item("StatusDs")) & "</a>&nbsp;</td>")

                        MISReportFx.PutValue(intMode, "</tr>")
                        ' -------------------------------------------------------------------------
                        intT3Count += 1
                    Loop            ' ONE Group 3 Loop
                    If Trim(strGroupName3) <> "" And intT3Count > 1 Then
                        PrintDetailTotal(intMode, "Sub Total", 1, dblT3Qty, dblT3Amount, dblT3CustComm, dblT3VendorComm, dblT3AgentComm, "Bold BorderTop")
                    End If
                    intT2Count += 1
                End While       ' ONE Group 2 Loop
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    PrintDetailTotal(intMode, "Total", 2, dblT2Qty, dblT2Amount, dblT2CustComm, dblT2VendorComm, dblT2AgentComm, "Bold BorderTop")
                End If
                intT1Count += 1
            Loop            ' ONE Group 1 Loop
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                PrintDetailTotal(intMode, "Total", 3, dblT1Qty, dblT1Amount, dblT1CustComm, dblT1VendorComm, dblT1AgentComm, "Bold BorderTop")
            End If
        End While       ' Main Loop

        '' ---- Print Summary - Grand Totals ---------------------------------------
        'MISReportFx.PutValue(intMode, "<tr>")
        'MISReportFx.PutValue(intMode, "<td colspan='" & (4 + intColCount) & "' align='left' valign='top' class='BorderTopSilver FourPX'>&nbsp;</td>")
        'MISReportFx.PutValue(intMode, "</tr>")
        PrintDetailTotal(intMode, "Grand Total", 4, dblGQty, dblGAmount, dblGCustComm, dblGVendorComm, dblGAgentComm, "silver Bold BorderTopSilver BorderBottomSilver")

        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
        '' -------------------------------------------------------------------------

    End Sub
    Private Sub PrintDetailTotal(ByVal intMode As Integer, ByVal sTotal As String, ByVal iColSpan As Integer, ByVal sumQty As Double, ByVal sumAmount As Double, ByVal sumCustComm As Double, ByVal sumVendorComm As Double, ByVal sumAgentComm As Double, ByVal sClass As String)
        Dim iTDPer As Integer
        iTDPer = 30 - 2 * (4 - iColSpan)
        MISReportFx.PutValue(intMode, "<tr class='yellow Bold'>")
        For i As Integer = iColSpan To 3
            MISReportFx.PutValue(intMode, "<td  width='2%' align='left' valign='middle' class='" & IIf(i = iColSpan, "BorderLeftSilver", "") & " BorderTop questions'>&nbsp;</td>")
        Next
        MISReportFx.PutValue(intMode, "<td colspan='" & iColSpan & "' width='" & iTDPer & "%' align='left' valign='middle' class='" & sClass & " BorderRight questions'>" & sTotal & "&nbsp;</td>")

        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        If Not IsHierachy(1) Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        If Not IsHierachy(11) Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumQty, "##,##0") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumAmount, strValueFormat) & "</td>")
        If blnAgentCommission AndAlso blnShowAgentComm Then MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumAgentComm, strValueFormat) & "</td>")
        If blnShowCustComm Then MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumCustComm, strValueFormat) & "</td>")
        If blnShowVendorComm Then MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumVendorComm, strValueFormat) & "</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------
    End Sub
    Private Function GetDetailAnchor(ByVal iRecType As Integer, ByVal sMasterType As String, ByVal sRowID As String, ByVal sAddOnVal1 As String, ByVal sAddOnVal2 As String, ByVal sAddOnVal3 As String) As String
        Dim sAnchorString, sParam1, sParam2, sParam3, sParam4, sParam5, sParam6 As String

        If MISReportFx.OpenMode > 5 Then Return ""

        '' RecType -- 1 : Partially Shipped; 3 : Ready to Ship;  5 : Invoice; 9 : Debit Note

        ' ---- Initialize Values --------------------------------------------------
        sParam1 = "" : sParam2 = "" : sParam3 = "" : sParam4 = "" : sParam5 = "" : sParam6 = ""

        Select Case iRecType
            Case 1          '' Partially Shipped
            Case 3          '' Ready to Ship
                sMasterType = "POI" : sParam1 = sAddOnVal1 : sParam2 = sRowID : sParam3 = "301015000"
            Case 5          '' Invoice
                sMasterType = "INVE" : sParam1 = sAddOnVal2
            Case 9          '' Debit Note
                sMasterType = "DEBITNOTE" : sParam1 = sAddOnVal3
            Case Else
                Select Case sMasterType
                    Case "BPO"
                        sParam1 = sRowID : sParam2 = "301015000"
                    Case "POI"
                        sParam1 = sAddOnVal1 : sParam2 = sRowID : sParam3 = "301015000"
                End Select
        End Select
        ' -------------------------------------------------------------------------

        If Trim(sMasterType) = "" Then Return ""

        ' ---- Build Anchor -------------------------------------------------------
        sAnchorString = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & sMasterType & Chr(34) & ", " _
            & Chr(34) & sParam1 & Chr(34) & ", " _
            & Chr(34) & sParam2 & Chr(34) & ", " _
            & Chr(34) & sParam3 & Chr(34) & ", " _
            & Chr(34) & sParam4 & Chr(34) & ", " _
            & Chr(34) & sParam5 & Chr(34) & ", " _
            & Chr(34) & sParam6 & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return sAnchorString
    End Function
    Public Sub FormatDetailColumn(ByVal intMode As Integer, ByRef intColCount As Integer)
        Dim strValue, strColumnHeading As String

        '--- Make Column Heading ------------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strValue = "Commission " & IIf(Trim(strInclude) <> "", "(" & Trim(strInclude) & ") ", "") & " Details"
        '------------------------------------------------------------------


        '--- Row 1 --------------------------------------------------------
        intColCount = 12 + IIf(Not IsHierachy(1), 1, 0) + IIf(Not IsHierachy(11), 1, 0)

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='30%' align='center' valign='middle' class='Header silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & strColumnHeading & ", PO#&nbsp;</td>")

        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Ref No</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "</td>")
        If Not IsHierachy(1) Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Customer</td>")
        If Not IsHierachy(11) Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Vendor</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Team</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Qty</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Order Amount</td>")
        If blnAgentCommission AndAlso blnShowAgentComm Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~54")) & " Commission</td>")
        If blnShowCustComm Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~36")) & " Commission</td>")
        If blnShowVendorComm Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Vendor Commission</td>")



        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>FCR Date</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Commission Date</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Due Date</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>PO Status</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "</tr>")
        '------------------------------------------------------------------


    End Sub
#End Region
#Region " Support Functions "
    Private Function GetDateCaption() As String
        Select Case Val(arrParamString(24))
            'Case 1 : Return "Invoice Date"
            'Case 11 : Return "AWB Date"
            'Case 12 : Return "Sailed-out Date"
            'Case 19 : Return "Commission Note Date"
            'Case 21 : Return "FCR Date"
            'Case 22 : Return "Payment Due Date"
            'Case 23 : Return "Document Sent Date"
            'Case 24 : Return "Document Receiving Date"
            'Case 25 : Return "Payment Date"
            Case 1 : Return "Order Booking Date - Receipt Period"
            Case 2 : Return "Delivery Date"
            Case 3 : Return "Commission Date"
            Case Else : Return ""
        End Select
        Return ""
    End Function
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(35)) = Val(arrParamString(34)) Or Val(arrParamString(35)) = Val(arrParamString(33)) Then arrParamString(35) = 0
        If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0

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
        intTopN = 0 : If Not blnPrintDetail AndAlso Not blnShowVariance Then intTopN = Val(arrParamString(48))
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
    Private Function IsHierachy(ByVal iID As Integer) As Boolean
        Return Val(arrParamString(33)) = iID Or Val(arrParamString(34)) = iID Or Val(arrParamString(35)) = iID
    End Function
    Private Function BuildSelectionCriteriaMIS() As String
        Dim strSelCriteria, strValue As String
        Dim blnHTML As Boolean

        strValue = ""
        blnHTML = InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1
        strSelCriteria = MISReportFx.SelectionCriteriaFullText

        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then
            ' -- Period Range --------------------------------------------------
            strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Period: " & GetDateCaption() + " From " + arrParamString(2) + " to " + arrParamString(3)
            ' ------------------------------------------------------------------
        End If
        ' --------------------------------------------------------------
        If blnHTML Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region

End Class
