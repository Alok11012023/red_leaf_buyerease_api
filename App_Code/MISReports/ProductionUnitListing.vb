' This class is created by Amit Tiwari On 27-Nov-2014 For showing the report of Production Unit Listing

Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class ProductionUnitListing
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtHdr As DataTable
    Private dtDetail As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, _
        strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2) As String
    Private strJoinON, strAddOnWhereForHdrTable, strAddOnWhereForDtlTable, strGroupString As String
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
        'strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhereForHdrTable = GetAdditionalCriteriaForHdrTable()
        ' ------------------------------------------------------------------
        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateProductionUnitListingQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)   'Report Header Part'
            If ds.Tables.Count > 1 Then dtDetail = ds.Tables(1) 'Report Detail Part'

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtHdr.Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            'Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtHdr)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        GenerateProductionUnitListingReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String ----------------------------
        'strValue = BuildSelectionCriteriaMIS()
        'MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ---------------------------------------------------------------

    End Sub

#Region " Generate Report "
    Private Sub GenerateProductionUnitListingReport(ByVal intMode As Integer)
        '----------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtHdr.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        ' Report Header Print Part
        FormatReportColumn(intMode)

        ' Data Entry Print Part
        Dim Dt_MainHdr As DataTable = IIf(arrParamString(33) = "1" And arrParamString(34) = "11", dtHdr.DefaultView.ToTable(True, "VendorID", "JobworkerName"), dtHdr.DefaultView.ToTable(True, "PActivity", "ProductionActivity"))
        Dim dr_Hdr() As DataRow
        Dim sVendorID, sVPO_RowID As String


        ' Jobworker and Production Activity details 
        For j = 0 To Dt_MainHdr.Rows.Count - 1
            sVendorID = Dt_MainHdr.Rows(j).Item(IIf(arrParamString(33) = "1" And arrParamString(34) = "11", "VendorID", "PActivity"))

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Val(j + 1) & "</td>")
            If arrParamString(33) = "1" And arrParamString(34) = "11" Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>" & Trim(Dt_MainHdr.Rows(j).Item("JobworkerName")) & "</td>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>" & Trim(Dt_MainHdr.Rows(j).Item("ProductionActivity")) & "</td>")
            End If

            

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='14' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            '' -------------------------------------------------------------------------

            dr_Hdr = dtHdr.Select(IIf(arrParamString(33) = "1" And arrParamString(34) = "11", "VendorID='" & sVendorID & "'", "PActivity='" & sVendorID & "'"))
            If dr_Hdr.Length > 0 Then
                For K = 0 To dr_Hdr.Length - 1
                    Dim dr_Input(), dr_Output() As DataRow

                    sVPO_RowID = Trim(dr_Hdr(K).Item("VPO_RowID"))

                    dr_Input = dtDetail.Select("VPOHdrID='" & sVPO_RowID & "' And Numval1 in (0,1) ")
                    dr_Output = dtDetail.Select("VPOHdrID='" & sVPO_RowID & "' And Numval1=2 ")

                    If (dr_Input.Length = 0 And dr_Output.Length = 0) Then
                        Continue For
                    End If


                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='green'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='2' valign='top' class=' BorderRight questext2 Bold " & IIf(K = 0, "BorderTopSilver", "") & "'>&nbsp;</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>" & Val(K + 1) & "</td>")
                    If arrParamString(33) = "1" And arrParamString(34) = "11" Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>" & Trim(dr_Hdr(K).Item("ProductionActivity")) & "</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>" & Trim(dr_Hdr(K).Item("JobworkerName")) & "</td>")
                    End If

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>" & Trim(dr_Hdr(K).Item("IIVPONO")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>" & Trim(dr_Hdr(K).Item("VPODate")) & "</td>")


                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>Item Blank</td>")
                    InputOutput_Print(sVPO_RowID, K)
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='8' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                Next
            End If

        Next

        ' Bottom Border
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='BorderTopSilver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='12' class='BorderTopSilver'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub

    ' Input And Output Material Details
    Private Sub InputOutput_Print(ByVal sVPO_HdrID As String, ByVal FL As Integer)
        Dim dr_Inp(), dr_Out() As DataRow
        Dim iMaxLoop, i_Inp, i_Out As Integer
        iMaxLoop = 0 : i_Inp = 0 : i_Out = 0
        dr_Inp = dtDetail.Select("VPOHdrID='" & sVPO_HdrID & "' And Numval1 in (0,1) ")
        dr_Out = dtDetail.Select("VPOHdrID='" & sVPO_HdrID & "' And Numval1=2 ")
        If Not dr_Inp Is Nothing Then
            i_Inp = dr_Inp.Length
        End If

        If Not dr_Out Is Nothing Then
            i_Out = dr_Out.Length
        End If

        iMaxLoop = IIf(i_Inp > i_Out, i_Inp, i_Out)
        If iMaxLoop = 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='6' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
            Exit Sub
        End If

        For M = 0 To iMaxLoop - 1

            If M > 0 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='green'>")
                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class='BorderRight questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class='BorderRight questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class='BorderRight questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class='BorderRight questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class='BorderRight questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class='BorderRight questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class='BorderRight questext2 Bold'>&nbsp;</td>")
            End If

            'Input
            If M < i_Inp And i_Inp > 0 Then
                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>" & Val(M + 1) & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>" & Trim(dr_Inp(M).Item("IntroCode")) & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>" & Val(dr_Inp(M).Item("QTY")) & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>" & Trim(dr_Inp(M).Item("CUnit")) & "</td>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='3' valign='top' class=' BorderRight questext2 Bold " & IIf(M = 0, "BorderTopSilver", "") & "'>&nbsp;</td>")
            End If

            'Output
            If M < i_Out And i_Out > 0 Then
                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>" & Val(M + 1) & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>" & Trim(dr_Out(M).Item("IntroCode")) & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>" & Val(dr_Out(M).Item("QTY")) & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class=' BorderRight BorderTopSilver questext2 Bold'>" & Trim(dr_Out(M).Item("CUnit")) & "</td>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='3' valign='top' class=' BorderRight questext2 Bold " & IIf(M = 0, "BorderTopSilver", "") & "'>&nbsp;</td>")
            End If

        Next

    End Sub

    ' Report Header Print Part
    Public Sub FormatReportColumn(ByVal intMode As Integer)

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        If (arrParamString(33) = "1" And arrParamString(34) = "11") Then
            MISReportFx.PutValue(intMode, "<td width='2%' colspan='2' align=center valign=middle class='silver BorderLeftSilver BorderBottom BorderTopSilver BorderRightWhite questext2 Bold'>Job Worker Detail</td>")
            MISReportFx.PutValue(intMode, "<td colspan='2' width='25%' align=center valign=middle class='silver BorderTopSilver BorderBottom BorderRightWhite questext2 Bold'>Activity Detail</td>")
        Else
            MISReportFx.PutValue(intMode, "<td colspan='2' width='25%' align=center valign=middle class='silver BorderTopSilver BorderBottom BorderRightWhite questext2 Bold'>Activity Detail</td>")
            MISReportFx.PutValue(intMode, "<td width='2%' colspan='2' align=center valign=middle class='silver BorderLeftSilver BorderBottom BorderTopSilver BorderRightWhite questext2 Bold'>Job Worker Detail</td>")
        End If

        MISReportFx.PutValue(intMode, "<td align=center colspan='2' valign=middle class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Vendor PO Detail</td>")

        MISReportFx.PutValue(intMode, "<td align=center colspan='3' valign=middle class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Input Material</td>")
        MISReportFx.PutValue(intMode, "<td align=center colspan='3' valign=middle class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Output Material</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        'Header Start
        If (arrParamString(33) = "1" And arrParamString(34) = "11") Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>S.No</td>")
            MISReportFx.PutValue(intMode, "<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>Job Worker</td>")

            MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>S.No</td>")
            MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Production Activity</td>")
            'MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Item No</td>")
        Else
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>S.No</td>")
            MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Production Activity</td>")
            'MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Item No</td>")

            MISReportFx.PutValue(intMode, "<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>S.No</td>")
            MISReportFx.PutValue(intMode, "<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>Job Worker</td>")
        End If

        MISReportFx.PutValue(intMode, "<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>VPO No.</td>")
        MISReportFx.PutValue(intMode, "<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>VPO Date</td>")

        'MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>S.No</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Item</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='2' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Issue Qty</td>")

        'MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>S.No</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Item</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center'  colspan='2' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Ordered Qty</td>")

        MISReportFx.PutValue(intMode, "</tr>")

    End Sub
#End Region

#Region " Build Query "
    Public Function GenerateProductionUnitListingQuery() As String
        Dim strQry As String

        ' Header Part
        strQry = " Select VHdr.pRowID As VPO_RowID, ISNULL(VHdr.IIVPONO, dbo.RemoveZero(VHdr.pRowID,3)) As IIVPONO, VHdr.VPODate, VHdr.VPOTypeID, VHdr.VendorID, ISNULL(AHdr.DisplayName, '') As JobworkerName, VHdr.PActivity, ISNULL(GM.MainDescr, '') As ProductionActivity " & _
                 " From VPOHdr VHdr " & _
                 " Left Join AssoHeader AHdr On AHdr.PRowID = VHdr.VendorID " & _
                 " Left Join GenMst GM On GM.PGenRowID = VHdr.PActivity " & _
                 " Where 1=1 And VHdr.VPOTypeID In ('31') AND ISNULL(VHdr.PActivity,'') <> '' " & strAddOnWhereForHdrTable

        ' Detail Part (Input & Output Material)
        strQry &= "          " & Chr(253) & "            "
        strQry &= " Select F.VPOHdrID,F.MaterialID,F.QTY,Mat.ItemDescr,F.numval1,Isnull(GMst.MainDescr,'') As CUnit,Isnull(Mat.ItemDescr,'') As IntroCode " & _
                  " from ( " & _
                  " Select Hdr.pRowID As VPOHdrID,Inp.MaterialID,Inp.numval1,Sum(Inp.Qty) As QTY from VPOInputMaterialDtl Inp " & _
                  " Inner Join VPOMRPref Ref on Ref.pRowID=Inp.VPOMRPrefID " & _
                  " Inner Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID " & _
                  " Where  Hdr.VPOTypeID='31' And Hdr.RecEnable=1 " & _
                  " Group By Hdr.pRowID,Inp.MaterialID,Inp.numval1 " & _
                  ") F " & _
                  " Left Join vwMaterialMst Mat on Mat.pRowID=F.MaterialID " & _
                  " Left Join GenMst GMst On GMst.pGenRowID=Mat.PurchUnitID And GMst.GenID='050' " & _
                  " Where F.numval1=0 " & _
                  " Union " & _
                  " Select VPOHdrID,MaterialID,Row.QTY,Isnull(LTRIM(RTRIM(Mat.ItemDescr)),'') As ItemDescr,Row.numval1,Isnull(GMst.MainDescr,'') As CUnit,Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As IntroCode " & _
                  " From (" & _
                  " Select Hdr.pRowID As VPOHdrID,Inp.MaterialID,Inp.numval1,Sum(Inp.Qty) As QTY from VPOInputMaterialDtl Inp " & _
                  " Inner Join VPOMRPref Ref on Ref.pRowID=Inp.VPOMRPrefID " & _
                  " Inner Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID " & _
                  " Where  Hdr.VPOTypeID='31' And Hdr.RecEnable=1 " & _
                  " Group By Hdr.pRowID,Inp.MaterialID,Inp.numval1 " & _
                  " ) Row " & _
                  " Left Join ItemMst Mat on Mat.pRowID=Row.MaterialID " & _
                  " Left Join GenMst GMst On GMst.pGenRowID=Mat.UnitID And GMst.GenID='050' " & _
                  " Where Row.numval1=1 " & _
                  " Union " & _
                  " Select T.VPOHdrID, T.MaterialID,T.QTY,Isnull(LTRIM(RTRIM(Mat.ItemDescr)),'') As ItemDescr, '2' as numval1, Isnull(GMst.MainDescr,'') As CUnit,Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As IntroCode " & _
                  " from ( " & _
                  " Select Hdr.pRowID As VPOHdrID,Outp.MaterialID,Sum(Qty) As 'QTY' from VPOOutputMaterialDtl Outp  " & _
                  " Inner Join VPOMRPref Ref on Ref.pRowID=Outp.VPOMRPrefID " & _
                  " Inner Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID " & _
                  " Where  Hdr.VPOTypeID='31' And Hdr.RecEnable=1 " & _
                  " Group By Hdr.pRowID,Outp.MaterialID  " & _
                  " ) T " & _
                  " Left Join ItemMst Mat on Mat.pRowID=T.MaterialID " & _
                  " Left Join GenMst GMst On GMst.pGenRowID=Mat.UnitID And GMst.GenID='050' "

        Return strQry
    End Function
    Private Function GetAdditionalCriteriaForHdrTable() As String
        Dim strSelQry As String = ""
        Dim strValue As String = ""
        ' ========================= Advance Search ============================

        ' -- Period -------------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4           ' 1 - JWO(Received) Date; 2 - Delevery Date; 3 - Date of Modified; 4 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 4, "recAddDt", IIf(Val(arrParamString(24)) = 3, "recDt", IIf(Val(arrParamString(24)) = 1, "VPODate", "DelvDate")))
                strSelQry &= " And VHdr." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, VHdr." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End Select
        ' -- End - Period --------------------------------------------------

        ' -- Status ----------------------------------------------
        If Trim(arrParamString(25)) <> "0" Then strSelQry &= " And VHdr.Status = '" & Trim(arrParamString(25)) & "' "

        ' -- Financial Year --------------------------------------
        If Trim(arrParamString(26)) <> "" Then strSelQry &= " And dbo.GetFiscalYear(ISNULL(Vhdr.VPODate,VHdr.recDt)) = '" & Trim(arrParamString(26)) & "' "

        ' -- Selection Criteria --------------------------------------------

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("VHdr.VendorID", arrParamString(81))              ' Jobworker Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("VHdr.PActivity", arrParamString(82))              ' Production Activity
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("bSrc.InputDescr", arrParamString(83))               ' Input Material
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("bSrc.OutputDescr", arrParamString(84))              ' Output Material

        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function

#End Region
End Class
