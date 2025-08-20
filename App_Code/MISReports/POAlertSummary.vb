Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class POAlertSummary
    Private MISReportFx As MISReports
    Private ds As DataSet

    Private arrParamString(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strReportCaption, strJoinON, strValue, strXValueSelIdx(2), strRowDataString As String

    Private ReportQuery, strBaseQry, strTemp As String
    Private dtTemp As DataTable
    Dim intReportLevel As Int16

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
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

        ' -- Set Row Data --------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------
    End Sub
    Public Sub GenerateMISReport()
        Dim strQuery As String

        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        strQuery = GeneratePOAlertSummaryQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQuery)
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

        ' -- Generate Report --------------------------------------------
        GeneratePOAlertSummary(MISReportFx.OpenMode)

        ' ---------------------------------------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ---------------------------------------------------------------
    End Sub

#Region " PO Alert Summary "
    Public Sub FormatReportColumn(ByVal intMode As Integer)

        Dim strColumnHeading As String

        ' ------- Load Variables -----------------------
        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        '------------------------------------------------

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        ' Row 1
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='40%' colspan = '3' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "<td width='20%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>PO Item (Order-Line) Count</td>")
        MISReportFx.PutValue(intMode, "<td width='20%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>PO Count</td>")
        MISReportFx.PutValue(intMode, "<td width='20%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questions Bold'>Item Count</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
    End Sub

    Private Sub GeneratePOAlertSummary(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, _
            strValue, strDrillAnchor, strAnchor, strGroupString As String
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        Dim intPOItemCount, intPOCount, intItemCount As Integer
        Dim intT1POItemCount, intT1POCount, intT1ItemCount As Integer
        Dim intT2POItemCount, intT2POCount, intT2ItemCount As Integer
        Dim intGPOItemCount, intGPOCount, intGItemCount As Integer
        '----------------------------------------------------------
        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='6' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0
        intGPOItemCount = 0 : intGPOCount = 0 : intGItemCount = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0
            intT1POItemCount = 0 : intT1POCount = 0 : intT1ItemCount = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0
                intT2POItemCount = 0 : intT2POCount = 0 : intT2ItemCount = 0
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    'tbl.POItemCount, tbl.POCount, tbl.ItemCount 

                    ' ---- Get Values into Variables ------------------------------------------
                    intPOItemCount = dtTemp.Rows(i).Item("POItemCount")
                    intPOCount = dtTemp.Rows(i).Item("POCount")
                    intItemCount = dtTemp.Rows(i).Item("ItemCount")
                    intT1POItemCount += intPOItemCount : intT1POCount += intPOCount : intT1ItemCount += intItemCount
                    intT2POItemCount += intPOItemCount : intT2POCount += intPOCount : intT2ItemCount += intItemCount
                    intGPOItemCount += intPOItemCount : intGPOCount += intPOCount : intGItemCount += intItemCount
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan = '3' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 3 To 5
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 5, "BorderRightSilver", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan = '2' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 3 To 5
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 5, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorStringMIS068(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        strValue = IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3")))
                        If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(i).Item("GroupName3"))
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor & strValue & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' colspan= '2' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")

                        strValue = IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3")))
                        If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(i).Item("GroupName3"))
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" _
                            & strDrillAnchor & strValue & "</a>&nbsp;</td>")
                    End If

                    ' All PO + Item - Count
                    ' strAnchor = GetAnchorStringMIS068("21~1|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(intPOItemCount > 0, Format(intPOItemCount, "##,##0"), "") & "</a></td>")

                    ' PO Count
                    'strAnchor = GetAnchorStringMIS068("21~2|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(intPOCount > 0, Format(intPOCount, "##,##0"), "") & "</a></td>")

                    ' Item - Count
                    'strAnchor = GetAnchorStringMIS068("21~4|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchor & IIf(intItemCount > 0, Format(intItemCount, "##,##0"), "") & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------
                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorStringMIS068(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan = '2' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")

                    ' All PO + Item Count
                    'strAnchor = GetAnchorStringMIS068("21~1|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT2POItemCount > 0, Format(intT2POItemCount, "##,##0"), "") & "</a></td>")

                    ' PO Count
                    'strAnchor = GetAnchorStringMIS068("21~2|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT2POCount > 0, Format(intT2POCount, "##,##0"), "") & "</a></td>")

                    ' Item Count
                    'strAnchor = GetAnchorStringMIS068("21~4|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intT2ItemCount > 0, Format(intT2ItemCount, "##,##0"), "") & "</a></td>")


                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1))
                strDrillAnchor = GetAnchorStringMIS068(strGroupString)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='38%' colspan= '2' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")

                ' All PO + Item Count
                'strAnchor = GetAnchorStringMIS068("21~1|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT1POItemCount > 0, Format(intT1POItemCount, "##,##0"), "") & "</a></td>")

                ' PO Count
                'strAnchor = GetAnchorStringMIS068("21~2|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT1POCount > 0, Format(intT1POCount, "##,##0"), "") & "</a></td>")

                ' Item Count
                'strAnchor = GetAnchorStringMIS068("21~4|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intT1ItemCount > 0, Format(intT1ItemCount, "##,##0"), "") & "</a></td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strDrillAnchor = GetAnchorStringMIS068("")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan= '3' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")

        ' All PO + Item Count 
        'strAnchor = GetAnchorStringMIS068("21~1|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(intGPOItemCount > 0, Format(intGPOItemCount, "##,##0"), "") & "</a></td>")

        ' PO Count
        'strAnchor = GetAnchorStringMIS068("21~2|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(intGPOCount > 0, Format(intGPOCount, "##,##0"), "") & "</a></td>")

        ' Item Count
        'strAnchor = GetAnchorStringMIS068("21~4|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intGItemCount > 0, Format(intGItemCount, "##,##0"), "") & "</a></td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")

    End Sub

    Public Function GeneratePOAlertSummaryQuery() As String
        Dim i As Int16
        Dim strSQL, strWhere, strValue1 As String
        Dim blnShowCommercialInfo As Boolean
        blnShowCommercialInfo = MISReportFx.CommonFxn.GetOption("301015011") Or Not MISReportFx.CommonFxn.GetOption("301015044")
        strWhere = ""

        ' -- Due Date ------------------------------------------------------
        If Trim(arrParamString(1)) <> "" Then
            strWhere &= " AND DateDiff(dd,POTnA.EstimatedDt, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat) & ") <= 0"
        End If
        ' ------------------------------------------------------------------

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

        ' -- Period --------------------------------------------------------
        Select Case Val(arrParamString(23))
            Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(23)) = 99, "recAddDt", IIf(Val(arrParamString(23)) = 98, "recDt", IIf(Val(arrParamString(23)) = 2, "BuyerPODt", "ReciptDate")))
                strWhere &= " And POHdr." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, POHdr." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 82, 87                 ' 82 - PI Sent ON; 87 - LC Receipt ON
                strValue = IIf(Val(arrParamString(23)) = 87, "LCReceivedON", "PISentON")
                strWhere &= " And POHdr." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, POHdr." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 11, 12, 13, 14, 15, 17, 18, 19
                If Val(arrParamString(23)) = 19 Then        ' 19 - Ship Date
                    strValue = "POItemHdr.ShipDt"
                ElseIf Val(arrParamString(23)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                ElseIf Val(arrParamString(23)) = 17 Then    ' 17 - ETD
                    If blnShowCommercialInfo Then
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                    Else
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                    End If
                ElseIf Val(arrParamString(23)) = 15 Then    ' 15 - Latest Delivery Date
                    If blnShowCommercialInfo Then
                        strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                    Else
                        strValue = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                    End If
                ElseIf Val(arrParamString(23)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "POItemHdr.ExtendedDt"
                ElseIf Val(arrParamString(23)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "POItemHdr.ExFactory"
                ElseIf Val(arrParamString(23)) = 12 Then    ' 12 - Confirmed for
                    strValue = "POItemHdr.ConfirmDelDt"
                Else                                        ' 11 - Delivery Date
                    strValue = "POItemHdr.DeliveryDt"
                End If
                strWhere &= " And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 6, 7, 9                   ' 6 - TnA Start Date; 7 - TnA End Date; 7 - TnA Generation Date
                strValue = IIf(Val(arrParamString(23)) = 6, "StartDt", IIf(Val(arrParamString(23)) = 7, "EndDt", "TnAAddDt"))
                strWhere &= " And POItemDtl." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 16                     ' 16 - Shipment Planned for
                strWhere &= " And POItemHdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                    "   Where vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                    "       And vsl.ETD >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, vsl.ETD) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "   ) "

            Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                strValue = IIf(Val(arrParamString(23)) = 26, "StartDt", IIf(Val(arrParamString(23)) = 27, "EndDt", "TnAAddDt"))
                strWhere &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "       And POItemDtl." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "   ) "

            Case 30, 31, 32, 33                     ' Activity Target: 30 - Any Activity; 31 - Inline; 32 - Mid; 33 - Final
                strValue = "" : strValue1 = ""
                strValue = "POTnA.EstimatedDt"
                strValue1 &= " And POTnA.ActualDt is null "

                If InStr("--31--51--", Val(arrParamString(23))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000001' "
                ElseIf InStr("--32--52--", Val(arrParamString(23))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000002' "
                ElseIf InStr("--33--53--", Val(arrParamString(23))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000003' "
                End If

                strWhere &= " And POItemDtl.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "   Where POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                    "       And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "       " & strValue1 & " " & _
                    "   ) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period -----------------------------------------------

        ' ---- Build Query ----------------------------------------------
        strSQL = " Select " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " COUNT(*) As POItemCount, COUNT(DISTINCT POItemDtl.pRowID) As POCount, COUNT(Distinct POItemHdr.ItemID) As ItemCount " & _
            " FROM POTnA " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " " & strJoinON & " " & _
            " WHERE (POHdr.Status < 20 Or POHdr.Status >= 70) " & _
            "       And POItemHdr.Status < 20 AND  POTnA.ActualDt IS NULL" & _
            "       And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "

        If Trim(strWhere) <> "" Then
            strSQL &= strWhere
        End If
        ' ---------------------------------------------------------------
        
        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")


        ' Product Category
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product Sub-Category
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
             " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
             " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
             " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
             " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Composition
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Quota Category
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Ship Via
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(107))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(108))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))

        ' Activity
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111))

        ' Team Coordinator
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112), "POHdr.TeamID in (Select th.pRowID From TeamHdr th " & _
            " Where th.pRowID = POHdr.TeamID ##WHERE##)")

        ' -- End - Selection Criteria ----------------------------

        ' -- Group by --------------------------------------------
        strValue = ""
        For i = 0 To 2
            If Trim(strXValueIDs(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs(i))
            If Trim(strXValue(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue(i))
        Next
        If Trim(strValue) <> "" Then strSQL &= " Group by " & strValue & " "
        ' -- End - Group by --------------------------------------

        ' -- Finalize Query --------------------------------------
        strSQL = " Select IsNull(tbl.GroupID1,'') As GroupID1, IsNull(tbl.GroupName1,'') As GroupName1, IsNull(tbl.GroupID2,'') As GroupID2, " & _
            " IsNull(tbl.GroupName2,'') As GroupName2, IsNull(tbl.GroupID3,'') As GroupID3, IsNull(tbl.GroupName3,'') As GroupName3, " & _
            " tbl.POItemCount, tbl.POCount, tbl.ItemCount " & _
            " From (" & strSQL & ") tbl " & _
            " Order by tbl.GroupName1, tbl.GroupName2, tbl.GroupName3  "
        ' ---------------------------------------------------------------
        Return strSQL
    End Function
#End Region

#Region " Support Functions "
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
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
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        strReportCaption = ""
        If Trim(strXCaption(0)) <> "" Then strReportCaption &= IIf(Trim(strReportCaption) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strReportCaption &= IIf(Trim(strReportCaption) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strReportCaption &= IIf(Trim(strReportCaption) = "", "", ", ") & Trim(strXCaption(2))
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

        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
    Private Function GetAnchorStringMIS068(ByVal ReplaceStringValue As String) As String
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

End Class
