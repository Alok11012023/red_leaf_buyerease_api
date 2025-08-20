Imports Microsoft.VisualBasic

Public Class ShipmentTrackingGraphicalReport
    Private MISReportFx As MISReports
    Public CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3), strInclude As String
    Private strJoinON, strRowDataString, strAddOnWhere, strYValueDivisor, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat, strValue As String
    Private dtDate1, dtDate2 As Date
    Private intReportLevel, intLeadTime, intTopN As Integer
    Private blnPrintDetail, bIncludeOthers As Boolean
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
        ' ------------------------------------------------------------

        ' ------- Check If Detailed Or Summary -----------------------
        blnPrintDetail = Val(arrParamString(38)) > 5
        ' ------------------------------------------------------------

        ' ---- Populate Include --------------------------------------
        strInclude = ""
        If Val(arrParamString(62)) = 1 Then strInclude = "Vendor"
        If Val(arrParamString(61)) >= 0 OrElse Val(arrParamString(62)) = 0 Then strInclude = "Customer"
        If Val(arrParamString(61)) = 1 And Val(arrParamString(62)) = 1 Then strInclude = "Total"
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

        ' =========================================================================================================
    End Sub
    Public Sub GenerateMISReport()
        Dim strQry, strValue As String
        bIncludeOthers = Val(arrParamString(63)) > 0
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
            dtCol = ds.Tables(1)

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
        GenerateSummary(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        '' -- Build Selection Criteria String -------------------------------
        'strValue = BuildSelectionCriteriaMIS()
        'MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        '' ------------------------------------------------------------------

    End Sub

#Region " Build Query "
    Public Function GenerateQuery() As String
        Dim strDateField, strWhere, strYValue, strQry, strView As String
        strWhere = "" : strDateField = "" : strYValue = "" : strQry = "" : strView = ""
        Dim intDtFormat As Int16 = 1

        strQry = " Select st.pRowID, st.SrNo, st.CustomerID, cust.DisplayName As Customer, " & _
            " ISNULL(st.VendorID,'') As VendorID, ven.DisplayName As Vendor, st.InvoiceNo, " & _
            " ISNULL(st.InvoiceID,'') As InvoiceID, " & _
            " st.StageID, ISNULL(gdStage.numVal1,0) As StageSeq, st.IsProcessed " & _
            " " & _
            " From ShipmentTracking st " & _
            " Inner Join AssoHeader cust on cust.pRowID = st.CustomerID " & _
            " Inner Join AssoHeader ven on ven.pRowID = st.VendorID " & _
            " Left Join InvoiceHdr Inv on Inv.pRowID = st.InvoiceID " & _
            " Left Join GenMst gdStage on gdStage.pGenRowID = st.StageID " & _
            " Where 1=1 "

        ' -- Quick Search ----------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strValue = Trim(arrParamString(47))
            strQry &= " And (st.InvoiceNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   Or ISNULL(st.SrNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   Or ISNULL(st.PONo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   Or ISNULL(st.PortOfLoading,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   Or cust.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   Or ven.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " ) "
        End If
        ' -- End - Quick Search ----------------------------------

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4, 98, 99             ' 1 - Invoice Date; 2 - Good Receiving Date; 3 - Document Receiving; 4 - Ex-factory Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "st.recAddDt", IIf(Val(arrParamString(24)) = 98, "st.recDt", IIf(Val(arrParamString(24)) = 4, "st.ExFactoryDt", IIf(Val(arrParamString(24)) = 3, "st.DocumentRecDt", IIf(Val(arrParamString(24)) = 2, "CargoRecDt", "Inv.InvDt")))))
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
                strQry &= " And ((Inv.Status = '00' And Inv.AWBNo is null) Or ISNULL(st.InvoiceID,'') = '') "
            Case 1         ' Open (Not sailed out)
                strQry &= " And (Inv.Status = '00' And Inv.AWBNo is null) "
            Case 2        ' Not Available in system
                strQry &= " And st.InvoiceID is null "
            Case 3        ' Sailed Out
                strQry &= " And Inv.AWBNo is not null "
            Case Else        'All
                ' DO Nothing
        End Select
        ' -- End - Status ----------------------------------------

        ' -- Selection Criteria ----------------------------------
        If Trim(arrParamString(81)) <> "" Then strQry &= " And ISNULL(st.CustomerID,'') " & _
            " " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strQry &= " And  ISNULL(st.VendorID,'')  " & _
            " " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
        If Trim(arrParamString(83)) <> "" Then strQry &= " And Inv.PortofLoading " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
        If Trim(arrParamString(84)) <> "" Then strQry &= " And Inv.PortofDischarge " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
        If Trim(arrParamString(85)) <> "" Then strQry &= " And Inv.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ")")
        If Trim(arrParamString(86)) <> "" Then strQry &= " And Inv.ShipVia " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
        ' -- End - Selection Criteria ----------------------------

       
        ' Load Stage Master
        strQry &= "Select MainDescr As Stage, pGenRowID, numVal1 As StageSeq From GenMst Where GenID = '610' Order by numVal1 "
        
        ' =========================================================================================================

        Return strQry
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

        '' 111 - Reserved

        ' Team Coordinator
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112), "POHdr.TeamID in (Select th.pRowID From TeamHdr th " & _
            " Where th.pRowID = POHdr.TeamID ##WHERE##)")
        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#Region " Summary Report "
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim intCol As Integer
        Dim strValue As String
       
        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='1%' align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver BorderBottomSilver questions Bold'>")
        MISReportFx.PutValue(intMode, "Sr. No</td>")
        MISReportFx.PutValue(intMode, "<td width='15%' align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver BorderBottomSilver questions Bold'>")
        MISReportFx.PutValue(intMode, "Customer</td>")
        MISReportFx.PutValue(intMode, "<td width='15%' align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver BorderBottomSilver questions Bold'>")
        MISReportFx.PutValue(intMode, "Vendor</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver BorderBottomSilver questions Bold'>")
        MISReportFx.PutValue(intMode, "Invoice</td>")

        For intCol = 0 To dtCol.Rows.Count - 1
            strValue = dtCol.Rows(intCol)("Stage")

            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderLeftSilver BorderBottomSilver " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "") & " questions Bold'>")
            MISReportFx.PutValue(intMode, strValue & "</td>")
        Next

        MISReportFx.PutValue(intMode, "</tr>")

    End Sub
    Private Sub GenerateSummary(ByVal intMode As Integer)
        Dim i, j, k As Integer

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='7' valign='middle' style='font-weight: bold; font-size: x-small; color: black; font-family: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0
       
        While i < dtTemp.Rows.Count     ' Detail Loop

            '' ---- Print Details ------------------------------------------------------
            'strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & IIf(intTopN > 0 AndAlso strGroupName3 = "[Others]", GetGroupID3(dtTemp, strGroupID1, strGroupID2, strGroupName3), strGroupID3) & "~" & strGroupName3)
            'strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

            MISReportFx.PutValue(intMode, "<tr>")

            MISReportFx.PutValue(intMode, "<td width='2%' align='center' nowrap class='BorderLeftSilver BorderBottom questext2'>" & (i + 1) & "</td>")
            MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderBottom BorderLeft questext2'>&nbsp;" & dtTemp.Rows(i)("Customer") & "&nbsp;</td>")
            MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderBottom BorderLeft questext2'>&nbsp;" & dtTemp.Rows(i)("Vendor") & "&nbsp;</td>")
            MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderBottom BorderLeft questext2' style='color:" & IIf(Trim(dtTemp.Rows(i)("InvoiceID")) = "", "red", "black") & "'>&nbsp;" & dtTemp.Rows(i)("InvoiceNo") & "&nbsp;</td>")

            For k = 0 To dtCol.Rows.Count - 1
                MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderLeft BorderBottom questext2' ")
                If (Val(dtCol.Rows(k)("StageSeq")) <= Val(dtTemp.Rows(i)("StageSeq"))) Then
                    MISReportFx.PutValue(intMode, " style='background-color:#00cc66;border-left:1px solid #00cc66;'>")
                End If
                MISReportFx.PutValue(intMode, "</td>")
            Next

            MISReportFx.PutValue(intMode, "</tr>")

            i += 1
            ' -------------------------------------------------------------------------
        End While       ' Detail Loop

        MISReportFx.PutValue(intMode, "<tr><td colspan='" & (4 + dtCol.Rows.Count) & "' class='BorderTopSilver'></td></tr>")
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")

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
#End Region

#Region " Support Functions "
    Private Function GetDateCaption() As String
        'Select Case Val(arrParamString(24))
        '    Case 1 : Return "Invoice Date"
        '    Case 11 : Return "AWB Date"
        '    Case 12 : Return "Sailed-out Date"
        '    Case 19 : Return "Commission Note Date"
        '    Case 21 : Return "FCR Date"
        '    Case 22 : Return "Payment Due Date"
        '    Case 23 : Return "Document Sent Date"
        '    Case 24 : Return "Document Receiving Date"
        '    Case 25 : Return "Payment Date"
        '    Case Else : Return ""
        'End Select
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
        intTopN = 0 : If Not blnPrintDetail Then intTopN = Val(arrParamString(48))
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
            strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Period: " & GetDateCaption()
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
