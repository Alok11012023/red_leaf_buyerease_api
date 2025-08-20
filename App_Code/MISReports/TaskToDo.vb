Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class TaskToDo
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCols, dtRows, dtPivot As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, _
        strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2) As String
    Private strJoinON, strJoinONInsp, strAddOnWhere, strGroupString, sTypeOfReport As String
    Private intReportLevel, intColumnCount As Int16

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        MISReportFx.blnHeaderFreeze = True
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

        ' =================== Load Variables =============================================================
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
        ' ================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry, strValue As String
        Dim dr() As DataRow

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GetMainQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            If Val(arrParamString(61)) = 1 Then
                dtRows = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupName1", "GroupID2", "GroupName2", "GroupID3", "GroupName3")
                dtTemp.DefaultView.Sort = "UserName"
                dtCols = dtTemp.DefaultView.ToTable(True, "UserID", "UserName")
            Else
                dtRows = dtTemp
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
        GenerateTaskToDoReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String ----------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ---------------------------------------------------------------

    End Sub


#Region " Build Query "
    Public Function GetMainQuery() As String
        Dim strDateField, strWhere, strQry, strView, strValue As String
        strDateField = "" : strWhere = "" : strQry = "" : strView = "" : strValue = ""

        ' -- Build View ----------------------------------------------------
        strView = " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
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
       
        If Val(arrParamString(23)) = 0 OrElse Val(arrParamString(23)) = 2 Then
            strQry &= GetQualityInspectionQuery()
        End If

        If (Val(arrParamString(23)) = 0) Then
            strQry &= "           UNION All          "
        End If

        If Val(arrParamString(23)) = 0 OrElse Val(arrParamString(23)) = 1 Then
            strQry &= GetTaskToDoQuery()
        End If

        ' =================== Build Main Query ==================================================================
        strQry = "" & _
            " Select " & strView & " " & IIf(Val(arrParamString(61)) = 1, "t.UserID, t.UserName,", "") & _
            " Convert(money,Sum(t.SpendMinutes)) As SpentMinutes " & _
            " From ( " & strQry & " ) t " & _
            " Where 1=1 " & IIf(Not MISReportFx.CommonFxn.GetOption("301092025"), "And t.UserID = '" & MISReportFx.CommonFxn.User.ID & "'", "") & _
            " Group By " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "", Trim(strXValueIDs(0)) & ",") & _
            " " & IIf(Trim(strXValue(0)) = "", "", Trim(strXValue(0)) & ",") & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "", Trim(strXValueIDs(1)) & ",") & _
            " " & IIf(Trim(strXValue(1)) = "", "", Trim(strXValue(1)) & ",") & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "", Trim(strXValueIDs(2)) & ",") & _
            " " & IIf(Trim(strXValue(2)) = "", "", Trim(strXValue(2)) & IIf(Val(arrParamString(61)) = 1, ", ", "")) & _
            " " & IIf(Val(arrParamString(61)) = 1, "t.UserID, t.UserName", "") & _
            " Order by " & _
            " " & IIf(Trim(strXValue(0)) = "", "", Trim(strXValue(0)) & ",") & _
            " " & IIf(Trim(strXValue(1)) = "", "", Trim(strXValue(1)) & ",") & _
            " " & IIf(Trim(strXValue(2)) = "", "", Trim(strXValue(2)) & IIf(Val(arrParamString(61)) = 1, ", ", "")) & _
            " " & IIf(Val(arrParamString(61)) = 1, "t.UserID, t.UserName", "")

        ' ========================================================================================================
        Return strQry
    End Function
    
    Private Function GetTaskToDoQuery() As String
        Dim strQry = "Select Distinct ut.pRowID, 0 As TaskType,"
        strQry &= " ut.CustomerID, CUST.DisplayName As Customer, "

        If Val(arrParamString(33)) = 2 OrElse Val(arrParamString(34)) = 2 OrElse Val(arrParamString(35)) = 2 OrElse arrParamString(82) <> "" Then
            strQry &= "ut.DepID As DepartmentID, gdDept.MainDescr As Department, "
        End If

        strQry &= " ut.TaskID, gdAct.MainDescr As Task, ut.UserID, um.UserName, " & _
            " /*(((Convert(Int,Left(ut.CompletedTime,2)) + Case When Convert(Int,Left(ut.CompletedTime,2)) < Convert(Int,Left(ut.StartTime,2)) Then 12 Else 0 End) * 60) + Convert(Int,Right(ut.CompletedTime,2))) " & _
            " - ((Convert(Int,Left(ut.StartTime,2)) * 60) + Convert(Int,Right(ut.StartTime,2)))" & _
            " As SpendMinutes*/ " & _
            " " & _
            " DateDiff(MI, DateAdd(MI,convert(int,right(ut.StartTime,2)),DateAdd(hh,convert(int,left(ut.StartTime,2)),ut.StartDt)), DateAdd(MI,convert(int,right(ut.CompletedTime,2)),DateAdd(hh,convert(int,left(ut.CompletedTime,2)),ut.CompleteDt))) As SpendMinutes " & _
            " From UserTaskDtl ut" & _
            " Inner Join GenMst gdAct On gdAct.pGenRowID = ut.TaskID AND gdAct.GenID = '045'" & _
            " Left Join AssoHeader Cust On Cust.pRowID = ut.CustomerID" & _
            " Left Join AssoDepartment AssoDept On AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = ut.DepID" & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID" & _
            " Inner Join UserMaster um On um.pUserID = ut.UserID And um.recEnable = 1" & _
            " Where Len(ISNULL(ut.StartTime,'0')) = 5 And LEN(ISNULL(ut.CompletedTime,'0')) = 5 " & _
            " " & strAddOnWhere

        ' Period
        If (Val(arrParamString(24)) = 1) Then
            strQry &= " And ut.StartDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, ut.StartDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If
        Return strQry
    End Function

    Private Function GetQualityInspectionQuery() As String
        Dim strQry = "Select Distinct QRHdr.pRowID, 1 As TaskType,"
        strQry &= " QRHdr.CustomerID, CUST.DisplayName As Customer, "

        If Val(arrParamString(33)) = 2 OrElse Val(arrParamString(34)) = 2 OrElse Val(arrParamString(35)) = 2 OrElse arrParamString(82) <> "" Then
            strQry &= "POHdr.DeptID As DepartmentID, gdDept.MainDescr As Department, "
        End If
        strQry &= " QRHdr.ActivityID As TaskID, gdAct.MainDescr As Task, sd.UserID, sd.UserName, " & _
           " (((Convert(int,left(QRHdr.CompleteTime,2)) + Case When Convert(int,left(QRHdr.CompleteTime,2)) < Convert(int,left(QRHdr.ArrivalTime,2)) Then 12 Else 0 End) * 60) + convert(int,right(QRHdr.CompleteTime,2)))" & _
           " - ((Convert(Int, Left(QRHdr.ArrivalTime, 2)) * 60) + Convert(Int, Right(QRHdr.ArrivalTime, 2)))" & _
           " As SpendMinutes" & _
           " From QRFeedBackHdr QRHdr"
        strQry &= " Inner Join AssoHeader Cust On Cust.pRowID = QRhdr.CustomerID"

        If Val(arrParamString(33)) = 2 OrElse Val(arrParamString(34)) = 2 OrElse Val(arrParamString(35)) = 2 OrElse arrParamString(82) <> "" Then
            strQry &= " Inner Join QRPOItemHdr QRIH On QRIH.QRHdrID = QRHdr.pRowID" & _
               " Inner Join QRPOITemDtl QRID On QRID.QRPOItemHdrID = QRIH.pRowID" & _
               " Inner JOin POItemDtl POID On POID.pRowID = QRID.POITemDtlRowID" & _
               " Inner Join POItemHdr POIH On POIH.pRowID = POID.POItemHDrID" & _
               " Inner Join POHdr On POHdr.pRowID = POIH.POID" & _
               " Left Join AssoDepartment AssoDept On AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID" & _
               " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID"
        End If

        strQry &= " Inner Join GenMst gdAct On gdAct.pGenRowID = QRHdr.ActivityID And gdAct.GenID = '045'" & _
           " Inner Join SubTeamDetail sd On sd.pRowID = QRHdr.InspectorID " & _
           " Inner Join UserMaster um On um.pUserID = sd.UserID And um.recEnable = 1" & _
           " Where Len(ISNULL(QRHdr.ArrivalTime,'0')) = 5 And Len(ISNULL(QRHdr.CompleteTime,'0')) = 5 " & _
           " " & Replace(Replace(Replace(Replace(strAddOnWhere, "ut.TaskID", "QRHdr.ActivityID"), "ut.UserID", "sd.UserID"), "ut.CatgID", "'" & Trim(arrParamString(25)) & "'"), "ut.CustomerID", "QRHdr.CustomerID")

        ' Period
        If (Val(arrParamString(24)) = 1) Then
            strQry &= " And QRHdr.InspectionDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, QRHdr.InspectionDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If
        Return strQry
    End Function
   
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry, strValue As String
        strSelQry = ""

        ' -- Activity --------------------------------------------
        Select Case Val(arrParamString(25))
            Case 99             ' All
                ' DO Nothing            
            Case Else
                If Trim(arrParamString(25)) <> "" Then strSelQry &= " And ut.CatgID = '" & Trim(arrParamString(25)) & "' "
        End Select

        '' -- Search ----------------------------------------------
        'If Trim(arrParamString(47)) <> "" Then
        '    strValue = Trim(arrParamString(47))
        '    strSelQry &= " And ( gdAct.MainDescr like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '        "   Or t.UserName like '" & Replace(Trim(strValue), "'", "''") & "%' )"
        'End If

        ' -- Right Side Selection Criteria -----------------------
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ut.CustomerID", arrParamString(81))              ' Customer
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("AssoDept.pRowID", arrParamString(82))            ' Department
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ut.TaskID", arrParamString(83))                  ' Task
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ut.UserID", arrParamString(84))                  ' User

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
        colXValue = MISReportFx.GetXValueTaskToDo(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueTaskToDo(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueTaskToDo(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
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
        If Trim(MISReportFx.URepID) = "" AndAlso Trim(arrParamString(24)) <> "0" Then
            strSelCriteria &= IIf(Trim(strSelCriteria) <> "", "<br />", "") _
                & "&nbsp; for the" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)
        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region

#Region " Task To Do Report "
    
    Private Sub GenerateTaskToDoReport(ByVal intMode As Integer)
        Dim i, iSr, intT1Count, intT2Count, intT3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed, blnPrintPO As Boolean
        Dim dblVal, dblValGrp1, dblValGrp2, dblValGrp3, GdblVal As Double
        Dim dblValGrp1User(), dblValGrp2User(), dblValGrp3User(), GdblValUser() As Double
        Dim dr() As DataRow
        Dim iUserCount As Int16 = 0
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

        i = 0 : iSr = 0 : intT1Count = 0 : intT2Count = 0 : intT3Count = 0
        If Not dtCols Is Nothing Then
            iUserCount = dtCols.Rows.Count
            ReDim Preserve dblValGrp1User(iUserCount)
            ReDim Preserve dblValGrp2User(iUserCount)
            ReDim Preserve dblValGrp3User(iUserCount)
            ReDim Preserve GdblValUser(iUserCount)
        End If

        While i < dtRows.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            blnGroup1Printed = False
            dblValGrp1 = 0
            If Not dtCols Is Nothing Then
                For j = 0 To iUserCount - 1
                    dblValGrp1User(j) = 0
                Next
            End If
            Do While i < dtRows.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtRows.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtRows.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtRows.Rows(i).Item("GroupName2"))
                blnGroup2Printed = False
                dblValGrp2 = 0
                If Not dtCols Is Nothing Then
                    For j = 0 To iUserCount - 1
                        dblValGrp2User(j) = 0
                    Next
                End If

                While i < dtRows.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtRows.Rows(i).Item("GroupID1") Or strGroupID2 <> dtRows.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtRows.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtRows.Rows(i).Item("GroupName3"))
                    blnGroup3Printed = False
                    dblValGrp3 = 0

                    Do While i < dtRows.Rows.Count     ' Group 3 Loop
                        If strGroupID1 <> dtRows.Rows(i).Item("GroupID1") Or strGroupID2 <> dtRows.Rows(i).Item("GroupID2") Or strGroupID3 <> dtRows.Rows(i).Item("GroupID3") Then Exit Do

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Not blnGroup1Printed And Trim(strGroupName1) <> "" Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class=' BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & 1 + iUserCount & "' align='left' valign='top' class=' BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup1Printed = True
                            intT2Count = 0
                            intT1Count = 0
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Not blnGroup2Printed And Trim(strGroupName2) <> "" Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class=' " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderRight  " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & 1 + iUserCount & "' align='left' valign='top' class=' BorderRightSilver  " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup2Printed = True
                            intT3Count = 0
                            intT2Count = 0
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group 3 Details ----------------------------------------------
                        iSr += 1
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='Right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>" & Format(iSr, "0") & "&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='4%' align='left' valign='top' class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight BorderTop questext2'>" & IIf(blnGroup3Printed, "&nbsp;", Trim(strGroupName3)) & "</td>")

                        blnGroup3Printed = True

                        ' ---- Calculation -------------------------------------
                        dblVal = dtTemp.Compute("Sum(SpentMinutes)", "GroupID1 = '" & Trim(dtRows.Rows(i).Item("GroupID1")) & "' And GroupID2 = '" & Trim(dtRows.Rows(i).Item("GroupID2")) & "' And GroupID3 = '" & Trim(dtRows.Rows(i).Item("GroupID3")) & "'")
                        GdblVal += dblVal : dblValGrp1 += dblVal : dblValGrp2 += dblVal : dblValGrp3 += dblVal
                        ' ------------------------------------------------------

                        ' Spent Sum
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='center' valign='top' class='" & IIf(iUserCount = 0, "BorderRightSilver", "BorderRight") & " BorderTop questext2'>" & Format(Math.Truncate(dblVal / 60) + ((dblVal Mod 60) / 100), "##,##0.##") & "</td>")

                        ' Users Columns
                        If Not dtCols Is Nothing Then
                            For j = 0 To iUserCount - 1
                                dblVal = 0
                                dr = dtTemp.Select("GroupID1 = '" & Trim(dtRows.Rows(i).Item("GroupID1")) & "' And GroupID2 = '" & Trim(dtRows.Rows(i).Item("GroupID2")) & "' And GroupID3 = '" & Trim(dtRows.Rows(i).Item("GroupID3")) & "' And UserID = '" & Trim(dtCols.Rows(j).Item("UserID")) & "'")
                                If dr.Length > 0 Then
                                    dblVal = dr(0).Item("SpentMinutes")
                                    GdblValUser(j) += dblVal : dblValGrp1User(j) += dblVal : dblValGrp2User(j) += dblVal : dblValGrp3User(j) += dblVal
                                End If
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='center' valign='top' class='" & IIf(j = iUserCount - 1, "BorderRightSilver", "BorderRight") & " BorderTop questext2'>" & Format(Math.Truncate(dblVal / 60) + ((dblVal Mod 60) / 100), "##,##0.##") & "</td>")
                            Next
                        End If

                        i += 1
                        intT3Count += 1
                    Loop    ' Detail Loop                   
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While   ' Group 3 Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel > 2, "", "class='yellow'") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='center' valign='top' class=' BorderTop questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>Sub Total</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='" & IIf(iUserCount = 0, "BorderRightSilver", "BorderRight") & " BorderTop questext2 Bold'>" & Format(Math.Truncate(dblValGrp2 / 60) + ((dblValGrp2 Mod 60) / 100), "##,##0.##") & "</td>")

                    ' Users Columns
                    If Not dtCols Is Nothing Then
                        For j = 0 To iUserCount - 1
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='" & IIf(j = iUserCount - 1, "BorderRightSilver", "BorderRight") & " BorderTop questext2 Bold'>" & Format(Math.Truncate(dblValGrp2User(j) / 60) + ((dblValGrp2User(j) Mod 60) / 100), "##,##0.##") & "</td>")
                        Next
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
            Loop    ' Group2 Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class=' BorderTop questions Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>Total</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='" & IIf(iUserCount = 0, "BorderRightSilver", "BorderRight") & " BorderTop questext2 Bold'>" & Format(Math.Truncate(dblValGrp1 / 60) + ((dblValGrp1 Mod 60) / 100), "##,##0.##") & "</td>")
                ' Users Columns
                If Not dtCols Is Nothing Then
                    For j = 0 To iUserCount - 1
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='" & IIf(j = iUserCount - 1, "BorderRightSilver", "BorderRight") & " BorderTop questext2 Bold'>" & Format(Math.Truncate(dblValGrp1User(j) / 60) + ((dblValGrp1User(j) Mod 60) / 100), "##,##0.##") & "</td>")
                    Next
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
        End While   ' Group1 Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>Grand Total</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='" & IIf(iUserCount = 0, "BorderRightSilver", "BorderRight") & " BorderTopSilver questext2 Bold'>" & Format(Math.Truncate(GdblVal / 60) + ((GdblVal Mod 60) / 100), "##,##0.##") & "</td>")
        ' Users Columns
        If Not dtCols Is Nothing Then
            For j = 0 To iUserCount - 1
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='" & IIf(j = iUserCount - 1, "BorderRightSilver", "BorderRight") & " BorderTopSilver questext2 Bold'>" & Format(Math.Truncate(GdblValUser(j) / 60) + ((GdblValUser(j) Mod 60) / 100), "##,##0.##") & "</td>")
            Next
        End If
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ' Bottom Border
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='BorderTopSilver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & 6 + iUserCount & "' class='BorderTopSilver'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading, strValueType As String

        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        intColumnCount = 1
        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr height='28'>")
        MISReportFx.PutValue(intMode, "<td width='2%' align=center valign=middle class='Header silver BorderLeftSilver BorderBottomSilver BorderTopSilver BorderRightSilver questext2 Bold'>Sr.</td>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='25%' align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")

        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>Spent Sum</td>")

        ' User Column
        If Val(arrParamString(61)) = 1 AndAlso Not dtCols Is Nothing Then
            For i = 0 To dtCols.Rows.Count - 1
                MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & dtCols.Rows(i).Item("UserName") & "&nbsp;</td>")
            Next
        End If

        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
#End Region
End Class
