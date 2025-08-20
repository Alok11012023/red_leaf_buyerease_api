Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class MRPVSProduction
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtAll As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, _
        strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2) As String
    Private strJoinON, strAddOnWhere, strGroupString, strSpecialSelCriteria As String
    Private intReportLevel, intColumnCount, intReportType As Int16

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
        intReportType = arrParamString(21)
        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry, strValue As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        If intReportType = 1 Then
            strQry = GenerateMRPVSProcess()
        Else
            strQry = GenerateMRPVSProduction()
        End If

        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtAll = ds.Tables(0)
            dtTemp = dtAll.DefaultView.ToTable(True, "GroupID1", "GroupName1", "GroupID2", "GroupName2", "GroupID3", "GroupName3")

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
        If intReportType = 1 Then
            GenerateMRPVSProcessReport(MISReportFx.OpenMode)
        Else
            GenerateMRPVSProductionReport(MISReportFx.OpenMode)
        End If

        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String ----------------------------
        'strValue = BuildSelectionCriteriaMIS()
        'MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ---------------------------------------------------------------

    End Sub

#Region " Generate Report "
    Private Sub GenerateMRPVSProductionReport(ByVal intMode As Integer)
        Dim i, iSr As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        Dim dblPrO, dblPO As Double
        Dim drPO, drMRP, drActivity As DataRow()
        '----------------------------------------------------------

        Dim iPo, iActivity_SNo As Integer
        Dim sPO_RowID, sPO_ItemHdr, sPO_ItemDtlID, sMRP_RowID, sMRP_CostSheetID As String
        Dim bln_PO, bln_Item, bln_Activity As Boolean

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
                        If strGroupID1 <> "" And Not blnGroup1Printed Then
                            iSr = iSr + 1
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>" & Trim(iSr) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '6
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '7
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '8
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '9
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '10
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderTop questext2 Bold'>&nbsp;</td>") '11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '12
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '13
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '14

                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If strGroupID2 <> "" And Not blnGroup2Printed Then
                            iSr = IIf(strGroupID1 = "", iSr + 1, iSr)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow' >")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>" & IIf(strGroupID1 = "", Trim(iSr + 1), "") & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Trim(strGroupName2) & "</td>")

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '6
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '7
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '8
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '9
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '10
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderTop questext2 Bold'>&nbsp;</td>") '11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '12
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '13
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '14

                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        '' -------------------------------------------------------------------------
                      

                        ' ---- Print Group Header 3 -----------------------------------------------
                        If strGroupID3 <> "" And Not blnGroup3Printed Then
                            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                            strAnchor = GetAnchorString(strGroupString)

                            iSr = IIf(strGroupID1 = "" And strGroupID2 = "", iSr + 1, iSr)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow' >")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>" & IIf(strGroupID1 = "" And strGroupID2 = "", Trim(iSr), "") & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & strAnchor & "" & Trim(strGroupName3) & "</a></td>")

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '6
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '7
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '8
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '9
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '10
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderTop questext2 Bold'>&nbsp;</td>") '11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '12
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '13
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '14

                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup3Printed = True
                        End If
                        ' '' -------------------------------------------------------------------------
                        drPO = dtAll.Select("GroupID1='" & strGroupID1 & "' And GroupID2='" & strGroupID2 & "' And GroupID3='" & strGroupID3 & "' ")
                       
                        iPo = 0

                        While iPo < drPO.Length                  'Po Level Start
                            sPO_RowID = Trim(drPO(iPo).Item("POID"))
                            bln_PO = False
                            Do While iPo < drPO.Length              'MRP or Item Level Start
                                If sPO_RowID <> Trim(drPO(iPo).Item("POID")) Then Exit Do
                                sPO_ItemHdr = Trim(drPO(iPo).Item("POItemHdrID"))
                                sPO_ItemDtlID = Trim(drPO(iPo).Item("PO_ItemDtlRowID"))
                                sMRP_RowID = Trim(drPO(iPo).Item("MRP_RowID"))
                                bln_Item = False
                                iActivity_SNo = 0
                                While iPo < drPO.Length              'Production Activity loop Start
                                    If sPO_RowID <> Trim(drPO(iPo).Item("POID")) Or sPO_ItemDtlID <> Trim(drPO(iPo).Item("PO_ItemDtlRowID")) Or sMRP_RowID <> Trim(drPO(iPo).Item("MRP_RowID")) Then Exit While
                                    sMRP_CostSheetID = Trim(drPO(iPo).Item("MCS_RowID"))
                                    bln_Activity = False
                                    iActivity_SNo = iActivity_SNo + 1
                                    Do While iPo < drPO.Length              'Material Level Start
                                        If sPO_RowID <> Trim(drPO(iPo).Item("POID")) Or sPO_ItemDtlID <> Trim(drPO(iPo).Item("PO_ItemDtlRowID")) Or sMRP_RowID <> Trim(drPO(iPo).Item("MRP_RowID")) Or sMRP_CostSheetID <> Trim(drPO(iPo).Item("MCS_RowID")) Then Exit Do
                                        'Po Detail Printed

                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='4' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight questext2 " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & "'><a class='questions' href=javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & sPO_RowID & Chr(34) & ") > " & IIf(Not bln_PO, Trim(drPO(iPo).Item("IIPONO")), "") & "</a></td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRightSilver " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a class='questions' href=javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & sPO_RowID & Chr(34) & ") > " & IIf(Not bln_PO, Trim(drPO(iPo).Item("BuyerPONO")), "") & "</a></td>")


                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a class='questions' href=javascript:CallForm(" & Chr(34) & "MRP" & Chr(34) & "," & Chr(34) & sMRP_RowID & Chr(34) & "," & Chr(34) & sPO_ItemDtlID & Chr(34) & ") >" & IIf(Not bln_Item, Trim(drPO(iPo).Item("MRP_RowID")), "") & "</a></td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a class='questions' href=javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & sPO_ItemHdr & Chr(34) & "," & Chr(34) & sPO_RowID & Chr(34) & ") >" & IIf(Not bln_Item, Trim(drPO(iPo).Item("PO_ItemNo")), "") & "</a></td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & IIf(Not bln_Item, Val(drPO(iPo).Item("MRPOverageQty")), "") & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRightSilver " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & IIf(Not bln_Item, Trim(drPO(iPo).Item("GMst_MRPItemUnit")), "") & "</td>")


                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='1' valign='top' class='" & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & IIf(Not bln_Activity, Trim(iActivity_SNo) & ".", "") & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRightSilver " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & IIf(Not bln_Activity, Trim(drPO(iPo).Item("MCS_ActivityName")), "") & "</td>")
                                        If Val(drPO(iPo).Item("Inp_Type")) > 0 Then
                                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a class='questions' href=javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & Trim(drPO(iPo).Item("Inp_ItemMatID")) & Chr(34) & ") >" & Trim(drPO(iPo).Item("Inp_ItemMatName")) & "</a></td>")
                                        Else
                                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a class='questions' href=javascript:CallForm(" & Chr(34) & "MET" & Chr(34) & "," & Chr(34) & Trim(drPO(iPo).Item("Inp_ItemMatID")) & Chr(34) & "," & Chr(34) & Trim(drPO(iPo).Item("Inp_MatTypeID")) & Chr(34) & "," & Chr(34) & Trim(drPO(iPo).Item("Inp_MatCatID")) & Chr(34) & ") >" & Trim(drPO(iPo).Item("Inp_ItemMatName")) & "</a></td>")
                                        End If

                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & Val(drPO(iPo).Item("Inp_ItemMatQty")) & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & Trim(drPO(iPo).Item("Inp_ItemUnit")) & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='1' " & IIf(Val(drPO(iPo).Item("Inp_ItemMatIssueQty")) > Val(drPO(iPo).Item("Inp_ItemMatQty")), "style='color:red;'", "") & " valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & Val(drPO(iPo).Item("Inp_ItemMatIssueQty")) & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' " & IIf(Val(drPO(iPo).Item("Inp_ItemMatIssueQty")) > Val(drPO(iPo).Item("Inp_ItemMatQty")), "style='color:red;'", "") & "  valign='top' class=' BorderRightSilver " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & Trim(drPO(iPo).Item("Inp_ItemUnit")) & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                                        'Po Detail Printed
                                        If Not bln_PO Then bln_PO = True
                                        If Not bln_Item Then bln_Item = True
                                        If Not bln_Activity Then bln_Activity = True


                                        iPo = iPo + 1
                                    Loop 'Material Level End

                                End While 'Production Activity loop End
                            Loop 'MRP or Item Level End
                        End While 'Po Level End




                        i += 1

                    Loop    ' Detail Loop
                End While   ' Group 3 Loop
            Loop    ' Group Loop
        End While   ' Group Loop

        ' Bottom Border
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='BorderTopSilver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='18' class='BorderTopSilver'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub

    Private Sub GenerateMRPVSProcessReport(ByVal intMode As Integer)
        Dim i, iSr As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        Dim dblPrO, dblPO As Double
        Dim drPO, drMRP, drActivity As DataRow()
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
                        If strGroupID1 <> "" And Not blnGroup1Printed Then
                            iSr = iSr + 1
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>" & Trim(iSr) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '6
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '7
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '8
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '9
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '10
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '12
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='1' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '12
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '13
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '14
                            'Mat Qty Detail 
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '1
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '2
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If strGroupID2 <> "" And Not blnGroup2Printed Then
                            iSr = IIf(strGroupID1 = "", iSr + 1, iSr)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow' >")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>" & IIf(strGroupID1 = "", Trim(iSr + 1), "") & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Trim(strGroupName2) & "</td>")

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '6
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '7
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '8
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '9
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '10
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '12
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '12
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '13
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '14

                            'Mat Qty Detail 
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '1
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '2
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        '' -------------------------------------------------------------------------

                        ' ---- Print Group Header 3 -----------------------------------------------
                        If strGroupID3 <> "" And Not blnGroup3Printed Then
                            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                            strAnchor = GetAnchorString(strGroupString)

                            iSr = IIf(strGroupID1 = "" And strGroupID2 = "", iSr + 1, iSr)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow' >")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>" & strAnchor & "" & IIf(strGroupID1 = "" And strGroupID2 = "", Trim(iSr), "") & "</a></td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Trim(strGroupName3) & "</td>")

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '6
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '7
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '8
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '9
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '10
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '12
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '12
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '13
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '14

                            'Mat Qty Detail 
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '1
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='2' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '2
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup3Printed = True
                        End If
                        ' '' -------------------------------------------------------------------------
                        drPO = dtAll.Select("GroupID1='" & strGroupID1 & "' And GroupID2='" & strGroupID2 & "' And GroupID3='" & strGroupID3 & "' ")
                        Dim iPo, iMat_SNo, iPro_SNo As Integer
                        Dim sPO_RowID, sPO_ItemHdr, sPO_ItemDtlID, sMRP_RowID, sMRP_CostSheetID, sMRP_ProcessRowID As String
                        Dim bln_PO, bln_Item, bln_Material, bln_Process As Boolean
                        iPo = 0
                        While iPo < drPO.Length                  'Po Level Start
                            sPO_RowID = Trim(drPO(iPo).Item("POID"))
                            bln_PO = False
                            Do While iPo < drPO.Length              'MRP or Item Level Start
                                If sPO_RowID <> Trim(drPO(iPo).Item("POID")) Then Exit Do
                                sPO_ItemHdr = Trim(drPO(iPo).Item("POItemHdrID"))
                                sPO_ItemDtlID = Trim(drPO(iPo).Item("PO_ItemDtlRowID"))
                                sMRP_RowID = Trim(drPO(iPo).Item("MRP_RowID"))
                                bln_Item = False
                                iMat_SNo = 0
                                While iPo < drPO.Length              'Production Activity loop Start
                                    If sPO_RowID <> Trim(drPO(iPo).Item("POID")) Or sPO_ItemDtlID <> Trim(drPO(iPo).Item("PO_ItemDtlRowID")) Or sMRP_RowID <> Trim(drPO(iPo).Item("MRP_RowID")) Then Exit While
                                    sMRP_CostSheetID = Trim(drPO(iPo).Item("MCS_RowID"))
                                    bln_Material = False : iMat_SNo = iMat_SNo + 1
                                    iPro_SNo = 0
                                    Do While iPo < drPO.Length              'Material Level Start
                                        If sPO_RowID <> Trim(drPO(iPo).Item("POID")) Or sPO_ItemDtlID <> Trim(drPO(iPo).Item("PO_ItemDtlRowID")) Or sMRP_RowID <> Trim(drPO(iPo).Item("MRP_RowID")) Or sMRP_CostSheetID <> Trim(drPO(iPo).Item("MCS_RowID")) Then Exit Do
                                        'Po Detail Printed
                                        iPro_SNo = iPro_SNo + 1


                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='4' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight questext2 " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & "'><a class='questions' href=javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & sPO_RowID & Chr(34) & ") > " & IIf(Not bln_PO, Trim(drPO(iPo).Item("IIPONO")), "") & "</a></td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRightSilver " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a class='questions' href=javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & sPO_RowID & Chr(34) & ") > " & IIf(Not bln_PO, Trim(drPO(iPo).Item("BuyerPONO")), "") & "</a></td>")


                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a class='questions' href=javascript:CallForm(" & Chr(34) & "MRP" & Chr(34) & "," & Chr(34) & sMRP_RowID & Chr(34) & "," & Chr(34) & sPO_ItemDtlID & Chr(34) & ") >" & IIf(Not bln_Item, Trim(drPO(iPo).Item("MRP_RowID")), "") & "</a></td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a class='questions' href=javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & sPO_ItemHdr & Chr(34) & "," & Chr(34) & sPO_RowID & Chr(34) & ") >" & IIf(Not bln_Item, Trim(drPO(iPo).Item("PO_ItemNo")), "") & "</a></td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & IIf(Not bln_Item, Val(drPO(iPo).Item("OverageQty")), "") & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRightSilver " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & IIf(Not bln_Item, Trim(drPO(iPo).Item("PO_ItemUnit")), "") & " </td>")

                                        'Material Detail
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='right' colspan='1' valign='top' class=' " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a>" & IIf(Not bln_Material, Trim(iMat_SNo) & ". ", "") & "</a></td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class='BorderRightSilver " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a class='questions' href=javascript:CallForm(" & Chr(34) & "MET" & Chr(34) & "," & Chr(34) & Trim(drPO(iPo).Item("Mat_ID")) & Chr(34) & "," & Chr(34) & Trim(drPO(iPo).Item("Mat_TypeID")) & Chr(34) & "," & Chr(34) & Trim(drPO(iPo).Item("Mat_CatID")) & Chr(34) & ") >" & IIf(Not bln_Material, Trim(drPO(iPo).Item("Mat_Name")), "") & "</a></td>")

                                        'Process
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='right' colspan='1' valign='top' class=' " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a>" & Trim(iPro_SNo) & ". " & "</a></td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a>" & Trim(drPO(iPo).Item("PRO_ProcessName")) & "</a></td>")

                                        'Raw Material
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'><a class='questions' href=javascript:CallForm(" & Chr(34) & "MET" & Chr(34) & "," & Chr(34) & Trim(drPO(iPo).Item("RMat_ID")) & Chr(34) & "," & Chr(34) & Trim(drPO(iPo).Item("RMat_TypeID")) & Chr(34) & "," & Chr(34) & Trim(drPO(iPo).Item("RMat_CatID")) & Chr(34) & ") >" & Trim(drPO(iPo).Item("RMat_Name")) & "</a></td>")


                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & Val(drPO(iPo).Item("RMat_Qty")) & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & Trim(drPO(iPo).Item("RMat_Unit")) & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='1' " & IIf(Val(drPO(iPo).Item("RMat_IssueQty")) > Val(drPO(iPo).Item("RMat_Qty")), "style='color:red;'", "") & " valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & Val(drPO(iPo).Item("RMat_IssueQty")) & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' " & IIf(Val(drPO(iPo).Item("RMat_IssueQty")) > Val(drPO(iPo).Item("RMat_Qty")), "style='color:red;'", "") & " valign='top' class=' BorderRightSilver " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & Trim(drPO(iPo).Item("RMat_Unit")) & "</td>")


                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & IIf(Not bln_Material, Val(drPO(iPo).Item("Mat_Qty")), "") & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & IIf(Not bln_Material, Trim(drPO(iPo).Item("Mat_Unit")), "") & "</td>")

                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='1' " & IIf(Val(drPO(iPo).Item("PRO_TotalRecieveQty")) > Val(drPO(iPo).Item("Mat_Qty")), "style='color:red;'", "") & " valign='top' class=' BorderRight " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & IIf(Not bln_Material, Val(drPO(iPo).Item("PRO_TotalRecieveQty")), "") & "</td>")
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' " & IIf(Val(drPO(iPo).Item("PRO_TotalRecieveQty")) > Val(drPO(iPo).Item("Mat_Qty")), "style='color:red;'", "") & " valign='top' class=' BorderRightSilver " & IIf(Not bln_PO, "BorderTopSilver", "BorderTop") & " questext2'>" & IIf(Not bln_Material, Trim(drPO(iPo).Item("Mat_Unit")), "") & "</td>")

                                      
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                                        'Po Detail Printed
                                        If Not bln_PO Then bln_PO = True
                                        If Not bln_Item Then bln_Item = True
                                        If Not bln_Material Then bln_Material = True
                                        If Not bln_Process Then bln_Process = True

                                        iPo = iPo + 1



                                    Loop 'Material Level End

                                End While 'Production Activity loop End
                            Loop 'MRP or Item Level End
                        End While 'Po Level End




                        i += 1

                    Loop    ' Detail Loop
                End While   ' Group 3 Loop
            Loop    ' Group Loop
        End While   ' Group Loop

        ' Bottom Border
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='BorderTopSilver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='24' class='BorderTopSilver'>&nbsp;</td>")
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


        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='2%' align=center valign=middle class='silver BorderLeftSilver BorderBottom BorderTopSilver BorderRightWhite questext2 Bold'>Sr.</td>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='25%' align=center valign=middle class='silver BorderTopSilver BorderBottom BorderRightSilver questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>PO Detail</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='4' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>MRP & Item Detail</td>")
        If intReportType = 1 Then
            intColumnCount = 24
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Material</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='7' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Process & Raw Material Detail</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='4' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Material Qty Detail</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td width='2%' colspan='1' align=center valign=middle class='silver BorderLeftSilver BorderBottom BorderRightWhite questext2 Bold'></td>")
            MISReportFx.PutValue(intMode, "<td width='2%' colspan='4' align=center valign=middle class='silver BorderBottom BorderRightSilver questext2 Bold'></td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>PO No</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Buyer PO</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>MRP No</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Item</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Qty</td>")

            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderRightSilver BorderBottom questext2 Bold'></td>")

            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Process</td>")

            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Raw Material</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Planned Qty</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Issued Qty</td>")

            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Planned Qty</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Received Qty</td>")
        Else
            intColumnCount = 18
            MISReportFx.PutValue(intMode, "<td align=center colspan='2' valign=middle class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Production Activity</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='5' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Material Detail</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td width='2%' colspan='1' align=center valign=middle class='silver BorderLeftSilver BorderBottom BorderRightWhite questext2 Bold'></td>")
            MISReportFx.PutValue(intMode, "<td width='2%' colspan='4' align=center valign=middle class='silver BorderBottom BorderRightSilver questext2 Bold'></td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>PO No</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Buyer PO</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>MRP No</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Item</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Qty</td>")

            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderRightSilver BorderBottom questext2 Bold'></td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Material</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Planned Qty</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Issued Qty</td>")
        End If
       
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
    Private Function GetAnchorString(ByVal ReplaceStringValue As String)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
        ElseIf Val(strXValueIdx(0)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
        Else
            Return ""
        End If
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~" & MISReportFx.RepID
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
             & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
             & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Build Query "
    Public Function GenerateMRPVSProduction() As String
        Dim strView, strDateField, strWhere, strQry, strValue As String

        strDateField = "" : strWhere = ""

        ' ------------------------------------------------------------------
        strQry = "Select "
        strQry &= " POHdr.pRowID As POID, POItemHdr.pRowID As POItemHdrID, POItemHdr.HotStatus, "
        strQry &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "
        'Po Detail
        strQry &= " POHdr.IIPoNo, POHdr.ReciptDate, "
        strQry &= "  POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, "
        strQry &= "  POStatus =  dbo.fnPOItemStatus(POHdr.Status, POItemHdr.Status, " & IIf(MISReportFx.IsPOApprovalEnabled, 1, 0) & "), "

        'Po Item Detail
        strQry &= " POItemDtl.pRowID As PO_ItemDtlRowID, POItemDtl.ItemID As PO_ItemID,Isnull(LTRIM(RTRIM(PoItem.ItemDescr)),'') As PO_ItemDescr, "
        strQry &= "  Isnull(Left(PoItem.ItemNo,2) + Convert(varchar,Convert(int,Substring(PoItem.ItemNo,3,8))),'') As PO_ItemNo,"
        strQry &= " Isnull(Color_Item.MainDescr,'') as PO_ItemColor, "
        strQry &= " Isnull(GMst_ItemUnit.MainDescr,'') As PO_ItemUnit, "
        strQry &= " Isnull(GMst_MRPItemUnit.MainDescr,'') As GMst_MRPItemUnit, "
        strQry &= " Isnull(POItemDtl.OrderQty,0) As PO_OrderQty, "
        strQry &= " Isnull(MRP.POItemQty,0) As POItemQty, "
        strQry &= " Isnull(MRP.ItemQty,0) As ItemQty, "
        strQry &= " Isnull(MRP.OverageQty,0) As MRPOverageQty, "
        strQry &= " Isnull(MRP.ItemUnit,'') As ItemUnitID, "

        'MRP Detail
        strQry &= "MRP.pRowID as MRP_ROWID, "
        strQry &= "MRP_CS.pRowID as MCS_ROWID, "
        strQry &= "MRP_CS.ComponentID As MCS_ActivityID, "
        strQry &= "Isnull(Activity.MainDescr,'') As MCS_ActivityName, "

        'Input Material and Item Detail
        strQry &= "MRP_Inp.pRowID as Inp_RowID,MRP_Inp.numval1 As Inp_Type, "
        strQry &= "MRP_Inp.MaterialID As Inp_ItemMatID, "
        strQry &= " (Case When MRP_Inp.numval1>0 then Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') Else Isnull(Mat.ItemDescr,'') End) As Inp_ItemMatName, "
        strQry &= " (Case When MRP_Inp.numval1>0 then Isnull(ItemUnit.MainDescr,'') Else Isnull(MatUnit.MainDescr,'') End) As Inp_ItemUnit, "
        strQry &= " Isnull(Mat.ItemTypeID,'') As Inp_MatTypeID, "
        strQry &= " Isnull(Mat.CategoryID,'') As Inp_MatCatID, "
        strQry &= " MRP_Inp.Quantity As Inp_ItemMatQty,(Select dbo.GetMRPIssueQty(MRP_CS.pRowID,MRP_Inp.pRowID,MRP_Inp.numval1,0)) As Inp_ItemMatIssueQty "

        'Table Start
        strQry &= " from  POMRPInputMaterial MRP_Inp "
        strQry &= " Left Join vwMaterialMst Mat on Mat.pRowID=MRP_Inp.MaterialID And MRP_Inp.numval1=0 "
        strQry &= " Left Join GenMst MatUnit On MatUnit.pGenRowID=Mat.PurchUnitID And MatUnit.GenID='050' And MRP_Inp.numval1=0 "
        strQry &= " Left Join ItemMst Item on Item.pRowID=MRP_Inp.MaterialID And MRP_Inp.numval1=1 "
        strQry &= " Left Join GenMst ItemUnit On ItemUnit.pGenRowID=Item.UnitID And ItemUnit.GenID='050' And MRP_Inp.numval1=1 "


        'MRP Joining Start
        strQry &= " Left Join POMRPCostSheet MRP_CS on MRP_CS.pRowID=MRP_Inp.POMRPCostSheetID And MRP_CS.ComponentType=2 "
        strQry &= " Left Join GenMst Activity On Activity.pGenRowID = Isnull(MRP_CS.ComponentID,'') And Activity.numVal3=3 And Activity.GenID='045' "
        strQry &= " Left Join POMRPHdr MRP on MRP.pRowID=MRP_CS.POMRPHdrID "
        'PO Item Detail
        strQry &= " Left Join POItemDtl POItemDtl on POItemDtl.pRowID=MRP.POItemDtlID  "
        strQry &= " Left Join ItemMst PoItem on PoItem.pRowID=POItemDtl.ItemID "
        strQry &= " Left Join GenMst GMst_ItemUnit On GMst_ItemUnit.pGenRowID=PoItem.UnitID And GMst_ItemUnit.GenID='050' "
        strQry &= " Left Join GenMst Color_Item On Color_Item.pGenRowID=POItemDtl.ColorID And Color_Item.GenID='010'  "
        strQry &= " Left Join GenMst GMst_MRPItemUnit On GMst_MRPItemUnit.pGenRowID=Isnull(MRP.ItemUnit,'') And GMst_MRPItemUnit.GenID='050' "
        'Po Table
        strQry &= " Left Join POItemHdr POItemHdr on POItemHdr.pRowID=POItemDtl.POItemHdrID  "
        strQry &= " Left Join POHdr POHdr on POHdr.pRowID=POItemHdr.POID  "
        strQry &= " Left JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID "
        strQry &= strJoinON

        strQry &= " Where MRP.recEnable=1 And MRP_CS.recEnable=1 And MRP_Inp.recEnable=1 " & strAddOnWhere & " "

        strQry &= " Order By GroupName1, GroupName2, GroupName3, POHdr.pRowID, POItemHdr.pRowID, POStatus "
        Return strQry
    End Function

    Public Function GenerateMRPVSProcess() As String
        Dim strView, strDateField, strWhere, strQry, strValue As String

        strDateField = "" : strWhere = ""

        ' ------------------------------------------------------------------
        strQry = "Select "
        strQry &= " POHdr.pRowID As POID, POItemHdr.pRowID As POItemHdrID, POItemHdr.HotStatus, "
        strQry &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "
        'Po Detail
        strQry &= " POHdr.IIPoNo, POHdr.ReciptDate, "
        strQry &= " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, "
        strQry &= "  POStatus =  dbo.fnPOItemStatus(POHdr.Status, POItemHdr.Status, " & IIf(MISReportFx.IsPOApprovalEnabled, 1, 0) & "), "

        'Po Item Detail
        strQry &= " POItemDtl.pRowID As PO_ItemDtlRowID, POItemDtl.ItemID As PO_ItemID,Isnull(LTRIM(RTRIM(PoItem.ItemDescr)),'') As PO_ItemDescr, "
        strQry &= "  Isnull(Left(PoItem.ItemNo,2) + Convert(varchar,Convert(int,Substring(PoItem.ItemNo,3,8))),'') As PO_ItemNo,"
        strQry &= " Isnull(Color_Item.MainDescr,'') as PO_ItemColor, "
        strQry &= " Isnull(GMst_ItemUnit.MainDescr,'') As PO_ItemUnit, "
        strQry &= " Isnull(POItemDtl.OrderQty,0) As PO_OrderQty, "
        strQry &= " Isnull(MRP.ItemQty,0) As PO_ItemQty, "
        strQry &= " Isnull(MRP.OverageQty,0) As OverageQty, "
        strQry &= " Isnull(MRP.ItemUnit,'') As ItemUnitID, "

        'MRP Detail
        strQry &= "MRP.pRowID as MRP_ROWID, "
        strQry &= "MRPCS.pRowID as MCS_ROWID, "
       

        'Material Detail
        strQry &= " Isnull(MRPCS.MaterialID,'') As Mat_ID,Isnull(Mat.ItemDescr,'') as Mat_Name, "
        strQry &= " Isnull(Color_M.MainDescr,'') as Mat_Color,Isnull(MRPCS.MaterialWidth,'') as Mat_MatWidth, "
        strQry &= " Isnull(GMst_M.MainDescr,'') As Mat_Unit,Isnull(MRPCS.TotalConsumptionQty,0) as Mat_Qty, "
        strQry &= " Isnull(Mat.ItemTypeID,'') As Mat_TypeID, "
        strQry &= " Isnull(Mat.CategoryID,'') As Mat_CatID, "

        'Raw Material Detail
        strQry &= " Isnull(RM.RMaterialID,'') As RMat_ID,Isnull(RMat.ItemDescr,'') as RMat_Name, "
        strQry &= " Isnull(Color_RM.MainDescr,'') as RMat_Color,Isnull(RM.Width,'') as RMat_MatWidth, "
        strQry &= " Isnull(GMst_RM.MainDescr,'') As RMat_Unit,Isnull(RM.ReqTotalQty,0) As RMat_Qty, "
        strQry &= " Isnull(RMat.ItemTypeID,'') As RMat_TypeID, "
        strQry &= " Isnull(RMat.CategoryID,'') As RMat_CatID, "
        'strQry &= " (Select dbo.GetMRPProssIssueQty(MRPCS.pRowID,Process.ProcessID,Isnull(RM.RMaterialID,''),Isnull(RM.ColorID,''),Isnull(RM.Width,''),0)) As RMat_IssueQty, "
        'Issue Qty------------------------15June
        strQry &= "Isnull(( " & _
            "Select Isnull(Sum(Isnull(Cdtl.Qty,0)),0)  " & _
            "From ChallanDtl Cdtl " & _
            "Inner Join ChallanPODtl CPODtl On CPODtl.ChallanDtlID=Cdtl.pRowID " & _
            "Inner Join ChallanHdr Hdr on Hdr.pRowID=Cdtl.ChallanHdrId " & _
            "Where Hdr.recEnable=1 And CPODtl.recEnable=1 And Hdr.Status='70' And Hdr.TrxType='23' And " & _
            "IsNull(CPODtl.VPoInputItemDtlID,'')  IN  " & _
            "( Select RM.pRowID From VPOItemDtl Dtl Inner Join VPORawMaterial RM on RM.VPOItemDtlID = Dtl.pRowID " & _
            "Inner Join VPOItemProcess PDTL on PDTL.VPORawMatID = RM.pRowID Inner Join VPOMRPRef Ref on Ref.VPOItemDtlID = Dtl.pRowID " & _
            "Inner Join VPOHdr Hdr on Hdr.pRowID=Dtl.VPOHdrID Where ComponentType=1 And Hdr.VPOTypeID='11' And Ref.MRPCostSheetID=MRPCS.pRowID   " & _
            "And RM.RMaterialID=Isnull(RM.RMaterialID,'') And Dtl.recEnable=1 And RM.recEnable=1 And Hdr.recEnable=1  And Ref.recEnable=1 And RM.ColorID=Isnull(RM.ColorID,'')  " & _
            "And PDTL.ProcessID=Process.ProcessID ) " & _
            "),0) As RMat_IssueQty,"
        'Issue Qty------------------------15June

        'Process Detail
        strQry &= " Process.ProcessID As PRO_ProcessID, "
        strQry &= " ISNULL(Activity.MainDescr,'') As PRO_ProcessName, "
        strQry &= " ISNULL(Process.TotalOutQty,0) As PRO_TotalOutQty, "
        'Recieve Qty------------------------15June
        strQry &= "Isnull(( " & _
            "Select Isnull(Sum(Isnull(Cdtl.Qty,0)),0)  " & _
            "From ChallanDtl Cdtl " & _
            "Inner Join ChallanPODtl CPODtl On CPODtl.ChallanDtlID=Cdtl.pRowID " & _
            "Inner Join ChallanHdr Hdr on Hdr.pRowID=Cdtl.ChallanHdrId " & _
            "Where Hdr.recEnable=1 And CPODtl.recEnable=1 And Hdr.Status='70' And Hdr.TrxType='13' And " & _
            "IsNull(CPODtl.VPoItemDtlID,'')  IN  " & _
            "( Select Dtl.pRowID From VPOItemDtl Dtl " & _
            "Inner Join VPOMRPRef Ref on Ref.VPOItemDtlID = Dtl.pRowID " & _
            "Inner Join VPOHdr Hdr on Hdr.pRowID=Dtl.VPOHdrID Where  Hdr.VPOTypeID='11' And Ref.MRPCostSheetID=MRPCS.pRowID   " & _
            "And Dtl.recEnable=1 And Hdr.recEnable=1  And Ref.recEnable=1 )  " & _
            "),0) As PRO_TotalRecieveQty "
        'Recieve Qty------------------------15June

        'strQry &= " (Select dbo.GetMRPProssIssueQty(MRPCS.pRowID,Process.MaterialID,Process.Processor,1)) As PRO_TotalRecieveQty "

        'Table Start
        strQry &= " from POMRPProcActivity Process "
        strQry &= " Inner Join POMRPRawMaterial RM on RM.pRowID=Process.POMRPRMID "
        strQry &= " Inner Join POMRPCostSheet MRPCS on MRPCS.pRowID=Process.POMRPCSID "
        strQry &= " Left Join GenMst Activity On Activity.pGenRowID = Process.ProcessID And Activity.GenID = '045' And Activity.numVal3 = 8 "
        strQry &= " Left Join POMRPHdr MRP on MRP.pRowID=MRPCS.POMRPHdrID "
        
        'Material Start
        strQry &= " Left Join vwMaterialMst Mat on Mat.pRowID=Isnull(MRPCS.MaterialID,'') "
        strQry &= " Left Join GenMst GMst_M On GMst_M.pGenRowID=Mat.PurchUnitID And GMst_M.GenID='050' "
        strQry &= " Left Join GenMst Color_M On Color_M.pGenRowID=MRPCS.ColorID And Color_M.GenID='010' "

        'Raw Material Start
        strQry &= " Left Join vwMaterialMst RMat on RMat.pRowID=Isnull(RM.RMaterialID,'') "
        strQry &= " Left Join GenMst GMst_RM On GMst_RM.pGenRowID=RM.CUnitID And GMst_RM.GenID='050' "
        strQry &= " Left Join GenMst Color_RM On Color_RM.pGenRowID=RM.ColorID And Color_RM.GenID='010'  "

        'PO Item Detail
        strQry &= " Left Join POItemDtl POItemDtl on POItemDtl.pRowID=MRP.POItemDtlID  "
        strQry &= " Left Join ItemMst PoItem on PoItem.pRowID=POItemDtl.ItemID "
        strQry &= " Left Join GenMst GMst_ItemUnit On GMst_ItemUnit.pGenRowID=Isnull(MRP.ItemUnit,'') And GMst_ItemUnit.GenID='050' "
        strQry &= " Left Join GenMst Color_Item On Color_Item.pGenRowID=POItemDtl.ColorID And Color_Item.GenID='010'  "

        'Po Table
        strQry &= " Left Join POItemHdr POItemHdr on POItemHdr.pRowID=POItemDtl.POItemHdrID  "
        strQry &= " Left Join POHdr POHdr on POHdr.pRowID=POItemHdr.POID  "
        strQry &= " Left JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID "
        strQry &= strJoinON

        strQry &= " Where MRP.recEnable=1 And MRPCS.recEnable=1 And Process.recEnable=1  And RM.recEnable=1  And MRPCS.ComponentType=1 And MRPCS.Buy=1 " & strAddOnWhere & " "


        strQry &= " Order By GroupName1, GroupName2, GroupName3, POHdr.pRowID, POItemHdr.pRowID, POStatus "
        Return strQry
    End Function

    Private Function GetAdditionalCriteria() As String
        Dim strSelQry, strValue, strValue1, strCommentView As String

        strSelQry = ""
        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- PO Types -----------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) < 20 Then
                strSelQry &= " And Convert(int, POHdr.POType) < 20 "
            Else
                strSelQry &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        If Val(MISReportFx.POTypes) = 900012 Then
            strSelQry &= " And Convert(int, POHdr.POType) > 50 "
            If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then
                strSelQry &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("POTypes")) & ") "
            End If
        Else
            strSelQry &= " And Convert(int, POHdr.POType) < 50 "
            If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
                strSelQry &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
            End If
        End If
        ' -- End - PO Types -----------------------------------------------

        ' -- Order Action -------------------------------------------------
        Select Case Val(arrParamString(23))
            Case 44                     ' 44 - POs not Confirmed
                strSelQry &= " And POItemHdr.ConfirmDelDt is Null "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "POs not Confirmed"

            Case 41                     ' 41 - T & A not made
                strSelQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "       And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
                    "   ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "T & A not made"

            Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                strCommentView = " Select cp1.pRowID, cp1.ContextType, cp1.ContextID " & _
                    " From Comment cp1 " & _
                    " Where cp1.ContextType = '51' " & _
                    " UNION " & _
                    " Select cp2.pRowID, cp2.ContextType, POItemHdr.POID as ContextID " & _
                    " From Comment cp2 " & _
                    " Inner Join POItemHdr POI on POI.pRowID = cp2.ContextID " & _
                    " Where cp2.ContextType = '52' " & _
                    " UNION " & _
                    " Select cp3.pRowID, cp3.ContextType, POItemHdr.POID as ContextID " & _
                    " From Comment cp3 " & _
                    " Inner Join POTnA on POTnA.pRowID = cp3.ContextID " & _
                    " Inner Join POItemDtl POD on POD.pRowID = POTnA.POItemDtlRowID " & _
                    " Inner Join POItemHdr POH on POH.pRowID = POD.POItemHdrID " & _
                    " Where cp3.ContextType = '41' "

                strSelQry &= " And (Select Count(*) from (" & strCommentView & ") c1 " & _
                    "               Where c1.ContextID = POHdr.pRowID "
                If Val(arrParamString(23)) = 31 Then
                    strSelQry &= " /* Comment Not Read by User */ " & _
                        " And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                           Where cl1.CommentHdrID = c1.pRowID " & _
                        "                               And cl1.recUser = '" & MISReportFx.UserID & "') " & _
                        " /* Comment have No Attention or Me as Attention */ " & _
                        " And ( " & _
                        " 	        ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
                        "       OR " & _
                        " 	        ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & MISReportFx.UserID & "') ) " & _
                        "      ) "
                End If
                strSelQry &= "           ) > 0 "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & IIf(Val(arrParamString(23)) = 31, "Have Unread Comments", "Have Comments")

            Case 51, 52, 53, 56                     ' 50 - Any Activity; 51 - Inline; 52 - Mid; 53 - Final; 56 - Activity Not done
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ")
                If InStr("--31--51--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                    strSpecialSelCriteria &= " Initial Inspection"
                ElseIf InStr("--32--52--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                    strSpecialSelCriteria &= " Mid Inspection"
                ElseIf InStr("--33--53--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                    strSpecialSelCriteria &= " Final Inspection"
                Else
                    strValue1 = ""
                    strSpecialSelCriteria &= " Any Activity"
                End If
                strSpecialSelCriteria &= " pending"
                strSelQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                    "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "       And POTnA.ActualDt is null " & _
                    "       " & strValue1 & " " & _
                    "   ) "

            Case 61, 62, 63, 66                    ' 61 - Invoice not made; 62 - Invoice made, but MR Approval pending; 63 - Invoice not Ready; 66 - Invoice Ready, but not Loaded
                strValue = "" : strValue1 = "" : strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ")
                If Val(arrParamString(23)) = 62 Then            ' 62 - Invoice made, but MR Approval pending
                    strValue = " And inv.MRApproval is null "
                    strSpecialSelCriteria &= "Have Invoice made, but MR Approval pending"
                ElseIf Val(arrParamString(23)) = 63 Then        ' 63 - Invoice not Ready
                    strValue = " And invH.Status <> '20' "
                    strSpecialSelCriteria &= "Invoice not Ready"
                ElseIf Val(arrParamString(23)) = 66 Then        ' 66 - Invoice Ready, but not Loaded 
                    strValue = " And invH.Status = '20' And invH.AWBNo is null "
                    strSpecialSelCriteria &= "Invoice Ready, but not Loaded "
                Else
                    strSpecialSelCriteria &= "Have Invoice not made"
                End If
                strSelQry &= " And POItemHdr.pRowID " & IIf(Val(arrParamString(23)) = 61, "not", "") & " in " & _
                    "           ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                    "                   Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status <> '50' " & _
                    "                   Where inv.POItemHdrID = POItemHdr.pRowID " & strValue & " " & _
                    "           ) "

            Case 71, 79             ' 71 - Invoice Loaded, but not Shipped; 79 - Invoice Shipped
                strSelQry &= " And POItemHdr.pRowID in " & _
                    "           ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                    "                   Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status = '20' " & _
                    "                   Inner Join VesselAWBDtl awb on awb.pRowID = invH.AWBNo " & _
                    "                   Inner Join VesselHeader vsl on vsl.pRowID = awb.VesselHdrID " & _
                    "                   Where inv.POItemHdrID = POItemHdr.pRowID " & _
                    "                       And vsl.ActETD is " & IIf(Val(arrParamString(23)) = 79, "not", "") & " null   " & _
                    "           ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & IIf(Val(arrParamString(23)) = 79, "Have Invoice Shipped", "Have Invoice Loaded, but not Shipped")

            Case 78        ' 78 - Intial Consolidation not done
                strSelQry &= " And POItemHdr.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "                   Where vslItm.POItemHdrRowID = POItemHdr.pRowID) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Intial Consolidation not done"

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Order Status -------------------------------------------

        ' -- Period -------------------------------------------------------
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                strValue1 = IIf(Val(arrParamString(24)) = 99, "PO Creation", IIf(Val(arrParamString(24)) = 98, "PO Modification", IIf(Val(arrParamString(24)) = 2, "Buyer PO Date", "Recieving Date")))
                strSelQry &= " And POHdr." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, POHdr." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") _
                    & "For the " & strValue1 & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)

            Case 11, 12, 13, 14, 15, 17, 18, 19
                If Val(arrParamString(24)) = 19 Then        ' 19 - Ship Date
                    strValue = "POItemHdr.ShipDt" : strValue1 = "Shipment"
                ElseIf Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                    strValue1 = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "23"))
                ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                    If MISReportFx.ShowCommercialInfo Then
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                    Else
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                    End If
                    strValue1 = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "25"))
                ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                    If MISReportFx.ShowCommercialInfo Then
                        strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                    Else
                        strValue = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                    End If
                    strValue1 = "Latest Delivery"
                ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "POItemHdr.ExtendedDt"
                    strValue1 = "Delivery" & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "28"))
                ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "POItemHdr.ExFactory"
                    strValue1 = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "24"))
                ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                    strValue = "POItemHdr.ConfirmDelDt"
                    strValue1 = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "22"))
                Else                                        ' 11 - Delivery Date
                    strValue = "POItemHdr.DeliveryDt"
                    strValue1 = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "21"))
                End If
                strSelQry &= " And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") _
                    & "For the " & strValue1 & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)

            Case 16                     ' 16 - Shipment Planned for
                strSelQry &= " And POItemHdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                    "   Where vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                    "       And vsl.ETD >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, vsl.ETD) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "   ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") _
                    & "For the Initial Conolidation" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)

            Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                strValue = IIf(Val(arrParamString(24)) = 26, "StartDt", IIf(Val(arrParamString(24)) = 27, "EndDt", "TnAAddDt"))
                strValue1 = IIf(Val(arrParamString(24)) = 26, "TnA Start", IIf(Val(arrParamString(24)) = 27, "TnA End", "TnA Generation"))
                strSelQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "       And POItemDtl." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "   ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") _
                    & "For the " & strValue1 & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)

            Case 30, 31, 32, 33, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                strValue = "" : strValue1 = "" : strCommentView = ""
                If Val(arrParamString(24)) < 50 Then
                    strValue = "POTnA.EstimatedDt"
                    strValue1 &= " And POTnA.ActualDt is null "
                Else
                    strValue = "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)"
                End If

                If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000001' " : strCommentView = "Inline Inspection"
                ElseIf InStr("--32--52--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000002' " : strCommentView = "Mid Inspection"
                ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000003' " : strCommentView = "Final Inspection"
                Else : strCommentView = "Activity"
                End If

                strSelQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                    "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "       And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "       " & strValue1 & " " & _
                    "   ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") _
                    & "For the " & strCommentView & " " & IIf(Val(arrParamString(24)) < 50, "Target", "Completion") _
                    & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period -------------------------------------------------

        ' -- Order Type ---------------------------------------------------
        If Val(arrParamString(25)) > 0 Then
            strSelQry &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Order Type: " & IIf(Val(arrParamString(25)) = 3, "Promotional", IIf(Val(arrParamString(25)) = 2, "Repeat", "Initial"))
        End If
        ' -- End - Order Type ---------------------------------------------

        ' -- Order Status ----------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open
                strSelQry &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "
            Case 20                 ' 20 - Hold
                strSelQry &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POItemHdr.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
            Case 10                 ' 10 - Pending to Approve
                If MISReportFx.IsPOApprovalEnabled Then strSelQry &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POItemHdr.Status,0) in (0,20) ) "
            Case 70                 ' 70 - Approved
                If MISReportFx.IsPOApprovalEnabled Then strSelQry &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POItemHdr.Status,0) in (0,20) ) "

            Case 50                  ' 50 - Cancelled
                strSelQry &= " And ((POHdr.Status = '50' And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "
            Case 65                  ' 65 - Closed
                strSelQry &= " And ( (POHdr.Status = '65' And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "

            Case 97                  ' 97 - Open POos
                strSelQry &= " And Convert(int,POHdr.Status) in (0,20,70) AND ISNULL(POItemHdr.Status,0) in (0,20) AND ISNULL(POItemHdr.Qty,0) > ISNULL(POItemHdr.ShippedQty,0) "
            Case 98                  ' 98 - Business (Open, Shipped, Hold), i.e., Shipped + Balance to Ship > 0
                strSelQry &= " And ( ISNULL(POItemHdr.ShippedQty,0) > 0 " & _
                    "                   Or ( " & _
                    "                           Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20) " & _
                    "                               And ISNULL(POItemHdr.Qty,0) >= ISNULL(POItemHdr.ShippedQty,0) " & _
                    "                       ) " & _
                    "           ) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Order Status ----------------------------------

        ' -- Ship Status --------------------------------------------------
        Select Case Val(arrParamString(27))
            Case 1                      ' 1 - Not Shipped
                strSelQry &= " And ISNULL(POItemHdr.ShippedQty,0) <= 0 "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Item Not Shipped"

            Case 2                      ' 2 - Shipment Started
                strSelQry &= " And (ISNULL(POItemHdr.ShippedQty,0) > 0) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Shipment Started"

            Case 3                      ' 3 - Part Shipped
                strSelQry &= " And ( Convert(int,POHdr.Status) in (0,20) And ISNULL(POItemHdr.Status,0) in (0,20) ) " & _
                    " And ISNULL(POItemHdr.ShippedQty,0) > 0 And ISNULL(POItemHdr.ShippedQty,0) < ISNULL(POItemHdr.Qty,0) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Item Part Shipped"

            Case 4                      ' 4 - Balance to Ship
                strSelQry &= " And ( Convert(int,POHdr.Status) in (0,20) And ISNULL(POItemHdr.Status,0) in (0,20) ) " & _
                    " And ISNULL(POItemHdr.ShippedQty,0) < ISNULL(POItemHdr.Qty,0) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Have Balance to Ship"

            Case 7                      ' 7 - Short Shipped
                strSelQry &= " And ( Convert(int,POHdr.Status) in (50,65) Or ISNULL(POItemHdr.Status,0) in (50,65) ) " & _
                    " And ISNULL(POItemHdr.ShippedQty,0) > 0 And ISNULL(POItemHdr.ShippedQty,0) < ISNULL(POItemHdr.Qty,0) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Item Short Shipped"

            Case 9                      ' 9 - Fully Shipped
                strSelQry &= " And (ISNULL(POItemHdr.ShippedQty,0) > 0) And (ISNULL(POItemHdr.ShippedQty,0) >= ISNULL(POItemHdr.Qty,0) Or (ISNULL(POItemHdr.ShippedQty,0) > 0 And ( Convert(int,POHdr.Status) in (50,65) Or ISNULL(POItemHdr.Status,0) in (50,65) ) ) ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Item Fully Shipped"

            Case Else                   ' ALL
                ' DO Nothing
        End Select
        ' -- End - Ship Status -----------------------------------

        ' -- Color Code ---------------------------------------------------
        If Val(arrParamString(28)) > 0 Then
            strSelQry &= " And POHdr.ColorID = " & (Val(arrParamString(28)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Color Level: " & IIf(Val(arrParamString(28)) = 3, "Green", IIf(Val(arrParamString(28)) = 2, "Yellow", "Red"))
        End If
        ' -- End - Color Code ---------------------------------------------

        ' -- PO Level -----------------------------------------------------
        If Trim(arrParamString(29)) <> "" Then
            strSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(29)) & "' "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Level: " & MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(29)) & "' ", "MainDescr")
        End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Search -------------------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            Select Case Val(arrParamString(30))
                Case 11             ' 11 - PO
                    strSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "   ) "

                Case 12             ' 12 - Customer                 
                Case 13             ' 13 - Vendor
                Case 14             ' 14 - Team
                Case 16             ' 16 - Company
                    strSelQry &= " And (ISNULL(co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' ) "

                Case 21             ' 21 - Item
                    strSelQry &= " And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemNo,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemDescr,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                        "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                        "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                        "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                        "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                        "           Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or itm.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   ) " & _
                        "           ) " & _
                        "   ) "
                Case 22             ' 22 - Voyage

                Case 24             ' 24 - Packing
                    strSelQry &= " And ( lTrim(RTrim(lTrim(RTrim(ISNULL(POItemHdr.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.UPCNo,''))))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.CBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.Weight,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case LTRIM(RTRIM(ISNULL(POItemHdr.OPDescr,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.OPDescr,''),3,100) +' '+ (Case Substring(ISNULL(POItemHdr.OPDescr,''),1,1) When '1' Then 'cm' Else 'inches' End) End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.OPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.OPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.OPWt,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcodeValue,''))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POItemHdr.IPDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.IPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.IPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.IPWt,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "
                Case 31             ' 31 - ACTIVITY
                    If intReportType = 1 Then
                        strSelQry &= " And ( Isnull(Activity.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' )"
                    Else
                        strSelQry &= " And ( Isnull(Activity.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' )"
                    End If
                Case Else           ' ALL
                    strSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        " Or POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemNo,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemDescr,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or lTrim(RTrim(lTrim(RTrim(ISNULL(POItemHdr.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.UPCNo,''))))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.CBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.Weight,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case LTRIM(RTRIM(ISNULL(POItemHdr.OPDescr,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.OPDescr,''),3,100) +' '+ (Case Substring(ISNULL(POItemHdr.OPDescr,''),1,1) When '1' Then 'cm' Else 'inches' End) End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.OPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.OPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.OPWt,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcodeValue,''))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POItemHdr.IPDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.IPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.IPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.IPWt,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                        "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                        "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                        "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                        "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                        "           Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or itm.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   ) " & _
                        "           ) " & _
                        " Or POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "
            End Select
        End If
        ' -- End - Search ----------------------------------------

        ' -- Financial Year --------------------------------------
        If Trim(arrParamString(31)) <> "" Then
            strSelQry &= " And dbo.GetFiscalYear(ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)) = '" & Trim(arrParamString(31)) & "' "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Financial Year: " & MISReportFx.FrontObject.RetrieveInfo("FinancialYear", "pRowID = '" & Trim(arrParamString(31)) & "' ", "YearName")
        End If
        ' -- End - Financial Year --------------------------------

        ' -- Item - New / Repeat ---------------------------------
        If Val(arrParamString(32)) > 0 Then
            strSelQry &= " And (Case When POItemHdr.ItemRepeat is not null Then POItemHdr.ItemRepeat Else dbo.IsSKURepeat(POItemHdr.pRowID) End) " & IIf(Val(arrParamString(32)) = 1, " < 1", " > 0") & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & IIf(Val(arrParamString(32)) = 1, "New Items", "Repeat Items")
        End If
        ' -- End - Item - New / Repeat ---------------------------

        ' -- Item Visibility -------------------------------------
        If Val(arrParamString(39)) > 0 Then strSelQry &= " And POItemHdr.HotStatus =  " & (Val(arrParamString(39)) - 1) & " "
        ' -- End - Item Visibility -------------------------------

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
        'Old
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        'New
        If intReportType = 1 Then
            strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Activity.pGenRowID", arrParamString(98))
        Else
            strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Activity.pGenRowID", arrParamString(97))
        End If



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
    Private Function BuildSelectionCriteriaMIS() As String
        Dim strSelCriteria As String

        strSelCriteria = MISReportFx.SelectionCriteriaFullText
        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then
            strSelCriteria &= IIf(Trim(strSelCriteria) <> "", "<br />", "") _
                & "&nbsp; for the" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)
        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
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
