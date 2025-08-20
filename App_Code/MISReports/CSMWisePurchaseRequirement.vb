Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class CSMWisePurchaseRequirement
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, _
        strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2) As String
    Private strJoinON, strAddOnWhere, strGroupString As String
    Private intReportLevel, intColumnCount As Int16

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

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
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateCSMWisePurchaseReqQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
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
            'Exit Sub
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
        GenerateCSMWisePurchaseReqReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String ----------------------------
        'strValue = BuildSelectionCriteriaMIS()
        'MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ---------------------------------------------------------------

    End Sub

#Region " Generate Report "
    Private Sub GenerateCSMWisePurchaseReqReport(ByVal intMode As Integer)
        Dim i, iSr As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strAnchor As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        Dim dblRate, dblWeight, dblWastage As Double
        '----------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='" & intColumnCount & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        FormatReportColumn(intMode)

        i = 0 : iSr = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            blnGroup1Printed = False

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                blnGroup2Printed = False

                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    blnGroup3Printed = False

                    Do While i < dtTemp.Rows.Count     ' Group 3 Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Not blnGroup1Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align='left' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Not blnGroup2Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group 3 Details ----------------------------------------------
                        iSr += 1
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & Format(iSr, "0") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='4%' align='left' valign='top' class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight BorderTop questext2'>" & Trim(strGroupName3) & "</td>")

                        blnGroup3Printed = True

                        dblRate = dtTemp.Rows(i).Item("Rate")
                        dblWeight = dtTemp.Rows(i).Item("Weight")
                        dblWastage = dtTemp.Rows(i).Item("WastePage")

                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strAnchor = GetAnchorString(strGroupString, "018POL", "402096000", dblRate)

                        ' Rate
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2'> " & dblRate & "&nbsp;</td>")

                        ' Weight
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strAnchor = GetAnchorString(strGroupString, "017", "401031000", dblWeight)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='middle' valign='top' class='BorderRight BorderTop questext2'>" & dblWeight & "&nbsp;</td>")

                        ' Wastage
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strAnchor = GetAnchorString(strGroupString, "017", "401031000", dblWastage)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='middle' valign='top' class='BorderRightSilver BorderTop questext2'>" & dblWastage & "&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        ' -------------------------------------------------------------------------

                        i += 1

                    Loop    ' Detail Loop
                End While   ' Group 3 Loop
            Loop    ' Group Loop
        End While   ' Group Loop

        ' Bottom Border
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='BorderTopSilver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='10' class='BorderTopSilver'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading As String

        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        intColumnCount = 7
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='2%' align=center valign=middle class='silver BorderLeftSilver BorderBottom BorderTopSilver BorderRightWhite questext2 Bold'>Sr.</td>")
        MISReportFx.PutValue(intMode, "<td colspan='5' width='25%' align=center valign=middle class='silver BorderTopSilver BorderBottom BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")

        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Rate</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Weight</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Wastage</td>")
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
    Private Function GetAnchorString(ByVal ReplaceStringValue As String, ByVal RepID As String, ByVal OptionID As String, ByVal Value As Double) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String
        'If Value < 1 Then Return "-"

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------       

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = GetParamString2Drill(ReplaceStringValue, strDrillParamText, RepID)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If MISReportFx.OpenMode > 5 Then Return ""
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
             & Chr(34) & RepID & Chr(34) & ", " _
             & Chr(34) & OptionID & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ", 1 , 0 )'>" _
             & Value & "</a>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Build Query "
    Public Function GenerateCSMWisePurchaseReqQuery() As String
        Dim strView, strDateField, strQry, strValue As String

        strDateField = ""

        ' -- Build View ----------------------------------------------------
        strView = " (Select " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "
        ' ------------------------------------------------------------------
        strValue = ""
        For i = 0 To 2
            If Trim(strXValueIDs(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs(i))
            If Trim(strXValue(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue(i))
        Next

        ' =================== Build Main Queries ==================================================================
        strQry = " Select CSM.GroupID1, CSM.GroupName1, " & _
                " CSM.GroupID2, CSM.GroupName2, " & _
                " CSM.GroupID3, CSM.GroupName3, " & _
                " CSM.RATE, CSM.WEIGHT, CSM.WASTEPAGE " & _
                " From "

        ' -- [Select Query - Rate, Weight And Wastage] -------------------------------------------
        strQry &= strView & " CS.RATE, CS.WEIGHT, CS.WASTEPAGE " & _
                " From POMRPCOSTSHEET CS " & _
                " LEFT JOIN POMRPHDR PMHDR ON PMHDR.PROWID = CS.POMRPHDRID " & _
                " LEFT JOIN POITEMDTL PIDTL ON PIDTL.PROWID = PMHDR.POITEMDTLID " & _
                " LEFT JOIN POItemHdr on POItemHdr.pRowID = PIDTL.POItemHdrID " & _
                " LEFT JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " LEFT JOIN ASSOHEADER CUST ON CUST.PROWID = POHDR.CUSTOMERID " & _
                " LEFT JOIN ASSOHEADER VEND ON VEND.PROWID = CS.VENDORID " & _
                " LEFT JOIN VWMATERIALMST MM ON MM.PROWID = CS.MATERIALID " & _
                " Where 1=1 AND CS.BUY = 1 " & " " & strAddOnWhere

        strQry &= " " & IIf(strValue <> "", "Group By " & strValue, "") & " ,CS.RATE, CS.WEIGHT, CS.WASTEPAGE ) CSM " & _
                " Order By CSM.GroupName1, CSM.GroupName2, CSM.GroupName3"
        ' ------------------------------------------------------------------
        ' =========================================================================================================
        Return strQry
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String = ""
        Dim strValue As String = ""

        ' == Advance Search Start ============================================================================

        ' -- Period -------------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 3, 4           ' 3 - Date of Modified; 4 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 4, "recAddDt", "recDt")
                strSelQry &= " And CS." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, CS." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End Select
        ' -- End - Period --------------------------------------------------

        ' -- Status ----------------------------------------------
        If Trim(arrParamString(25)) <> "0" Then strSelQry &= " And POHdr.Status = '" & Trim(arrParamString(25)) & "' "

        ' -- Financial Year --------------------------------------
        If Trim(arrParamString(26)) <> "" Then strSelQry &= " And dbo.GetFiscalYear(CS.recDt) = '" & Trim(arrParamString(26)) & "' "

        ' -- Material --------------------------------------------
        If Trim(arrParamString(60)) <> "" Then strSelQry &= " And CS.MaterialID = '" & Trim(arrParamString(60)) & "' "

        ' == Advance Search End ============================================================================

        ' -- Selection Criteria Start --------------------------------------------

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))              ' Customer
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("CS.VendorID", arrParamString(82))                   ' Supplier

        ' Material Type
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ItemTypeID ", Trim(arrParamString(83)), "CS.MaterialID in (Select itm.pRowID From MaterialMst itm" & _
            " Where itm.pRowID = CS.MaterialID ##WHERE## )")

        ' Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.CategoryID ", Trim(arrParamString(84)), "CS.MaterialID in (Select itm.pRowID From MaterialMst itm" & _
            " Where itm.pRowID = CS.MaterialID ##WHERE## )")

        ' Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

        ' Supplier Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(86)), "CS.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = CS.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' -- Selection Criteria End ----------------------------------------------

        Return strSelQry
    End Function
#End Region

#Region " Support Functions "
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""

        '' Column Value = 18 => 39
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(35)) = Val(arrParamString(34)) Or Val(arrParamString(35)) = Val(arrParamString(33)) Then arrParamString(35) = 0
        If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0
        ' ------------------------------------------------------------------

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
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = MISReportFx.GetXValueMISCSMWisePurReq(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueMISCSMWisePurReq(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueMISCSMWisePurReq(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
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

    Public Function GetParamString2Drill(ByVal strReplaceStringValue As String, ByRef strlParamText As String, ByRef RepID As String) As String
        Dim ijk As Integer
        Dim strlParamIDs, arrlParamIDs(), arrlParamText() As String
        Dim arrReplaceStringValue(), arrRow() As String

        ' ---- Verify Values to Replace ------------------------------
        arrReplaceStringValue = strReplaceStringValue.Split("|")
        ' ------------------------------------------------------------

        ' ---- Initialize Array --------------------------------------
        arrlParamIDs = MISReportFx.SelectionCriteria.Split("|")
        If arrlParamIDs.Length < 120 Then ReDim Preserve arrlParamIDs(119)
        arrlParamText = MISReportFx.SelectionCriteriaText.Split("|")
        If arrlParamText.Length < 40 Then ReDim Preserve arrlParamText(39)
        ' ------------------------------------------------------------

        ' ---- Set Array ---------------------------------------------
        For ijk = 0 To arrReplaceStringValue.Length - 1
            arrRow = arrReplaceStringValue(ijk).Split("~")
            If arrRow.Length < 3 Then ReDim Preserve arrRow(2)
            If Val(arrRow(0)) >= 0 And Val(arrRow(0)) < arrlParamIDs.Length Then
                arrlParamIDs(Val(arrRow(0))) = Trim((arrRow(1)))
                If Val(arrRow(0)) >= 81 And Val(arrRow(0)) < arrlParamIDs.Length Then
                    arrlParamText(Val(arrRow(0)) - 81) = Trim((arrRow(2)))
                End If
            End If
        Next
        ' ---- Set Selection Criterial to All ------------------------
        arrlParamIDs(32) = "0" ' Item - All
        arrlParamIDs(28) = "0" ' Color Code - All
        arrlParamIDs(61) = "1" ' Include Sr.No

        If (RepID = "017") Then
            arrlParamIDs(22) = "" ' Type - All
            arrlParamIDs(23) = "0" ' Action - All
            arrlParamIDs(27) = "0" ' Receipt Status - All
            arrlParamIDs(29) = "" ' PO Level - All
            arrlParamIDs(30) = "0" ' Search - All
            arrlParamIDs(33) = "0" ' Visibility - All
        Else ' 018POL
            arrlParamIDs(23) = "" ' Company - All
            arrlParamIDs(25) = "" ' Type - All            
            arrlParamIDs(26) = arrlParamIDs(27).Split("~")(0) ' PO Status 
        End If

        ' ------------------------------------------------------------

        ' ---- Initialize Array --------------------------------------
        strlParamIDs = "" : strlParamText = ""
        For ijk = 0 To arrlParamIDs.Length - 1
            strlParamIDs &= IIf(ijk > 0, "|", "") & arrlParamIDs(ijk)
            If ijk < arrlParamText.Length Then strlParamText &= IIf(ijk > 0, "|", "") & arrlParamText(ijk)
        Next
        ' ------------------------------------------------------------

        Return strlParamIDs
    End Function
#End Region
End Class
