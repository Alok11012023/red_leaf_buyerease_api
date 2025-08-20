Namespace BuyerEase

    Partial Class CommonHelp
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public dsProcess As New DataSet
        Public dtHelp As New DataTable
        Public intProcessID As Integer
        Public strProcessParam, strReturnValue, strReturnField, strFieldPrefix As String
        Public arrProcessParam(), arrReturnField(0), arrReturnValue() As String
        Public intDtFormat As Integer
#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            CommonFxn = Session("CommonFxn")

            intProcessID = Val(Request("ProcessID"))
            arrProcessParam = Split(Replace(Replace(Request("ProcessParam"), "_", " "), "//", "&"), "|")
            arrReturnField = Split(Request("ReturnField"), "|")
            strFieldPrefix = IIf(Trim(Request("FieldPrefix")) = "", "document.Form1", Request("FieldPrefix"))
            If arrReturnField.Length > 0 Then ReDim arrReturnValue(arrReturnField.Length - 1)

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            Select Case intProcessId
                Case 6             ' Save Time Zones
                    SaveTimeZones()
                Case 10            ' Size of the Size Group 
                    SizeofSizeGroup()
                Case 20            ' Previous Claim Amount for Claims
                    GetPreviousClaimAmt()
                Case 71            ' Sample Size Descr, Qty, and Major & Minor Defects Allowed
                    GetQRSampleSizeAndDefects()
            End Select
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Size(s) for a given Size Group "
        Private Sub SizeofSizeGroup()
            Dim strQry As String
            Dim i As Integer
            strQry = "Select SizeGroupDescr, pRowID From GenSizeGroupMst " & _
               " Where GenRowID = '" & arrProcessParam(0) & "' " & _
               " Order By SeqNo "
            dsProcess = CommonFxn.GetData(strQry)
            dtHelp = dsProcess.Tables(0)

            If dtHelp.Rows.Count = 0 Then
                arrReturnValue(0) = "&nbsp;"
            Else
                For i = 0 To dtHelp.Rows.Count - 1
                    arrReturnValue(0) = arrReturnValue(0) & IIf(i = 0, "", "|") & dtHelp.Rows(i).Item("SizeGroupDescr")
                Next
            End If
            arrReturnValue(0) &= "@#$%" & dtHelp.Rows.Count & "@#$%"
        End Sub
#End Region

#Region " Update TIme Zone - selected by the user "
        Private Sub SaveTimeZones()
            Dim strQry As String
            Dim intTimeZone, intSuccess As Int16

            intTimeZone = IIf(Val(arrProcessParam(0)) = 0, 1, 2)

            strQry = "Update UserMaster Set TimeZoneID" & intTimeZone & " = " & _
                " " & IIf(Trim(arrProcessParam(1)) = "", "null", "'" & Trim(arrProcessParam(1)) & "'") & " " & _
                " Where pUserID = '" & CommonFxn.User.ID & "' "
            intSuccess = CommonFxn.ExecuteQuery(strQry)

            arrReturnValue(0) &= "@#$%" & intSuccess & "@#$%"
        End Sub
#End Region
        Private Sub GetPreviousClaimAmt()
            Dim strQry As String
            Dim i As Integer
            strQry = "Select IsNulL(Sum(AdjustNow),0) as PreviousClaimAmt From ClaimAdjustDtl " & _
               " Where pRowID <> '" & arrProcessParam(0) & "' " & _
               " And InvID = '" & arrProcessParam(1) & "' "

            dsProcess = CommonFxn.GetData(strQry)
            dtHelp = dsProcess.Tables(0)

            If dtHelp.Rows.Count = 0 Then
                arrReturnValue(0) = 0
            Else
                arrReturnValue(0) = Format(dtHelp.Rows(0).Item("PreviousClaimAmt"), "##0.##")
            End If
            'arrReturnValue(0) &= "@#$%" & dtHelp.Rows.Count & "@#$%"
        End Sub

#Region " Sample Size Descr, Qty, and Major & Minor Defects Allowed "
        Private Sub GetQRSampleSizeAndDefects()
            Dim strQry As String

            If arrProcessParam.Length < 4 Then ReDim Preserve arrProcessParam(3)

            ' -- Get Sample Size Descr & Qty -----------------------------
            strQry = " Select Top 1 tbl.SampleCode as SampleSizeID, tbl.BatchSize, gd.MainDescr as SampleSizeDescr, gd.numVal1 As SampleSizeQty " & _
                " From (Select Top 1 SampleCode, BatchSize From InspLvlDtl " & _
                " Where InspHdrID = '" & arrProcessParam(0) & "' And SignDescr = '<=' " & _
                "           And BatchSize >= " & Val(arrProcessParam(1)) & " " & _
                "                       Union                       " & _
                " Select Top 1 SampleCode, BatchSize From InspLvlDtl " & _
                " Where InspHdrID = '" & arrProcessParam(0) & "' And SignDescr = '>' " & _
                " Order by BatchSize Asc) tbl " & _
                " Inner Join GenMst gd on gd.GenID = '320' and gd.pGenRowID = tbl.SampleCode "
            dsProcess = CommonFxn.GetData(strQry)
            If dsProcess.Tables(0).Rows.Count < 1 Then arrReturnValue(0) = "&nbsp;|0|0|0"

            arrReturnValue(0) = dsProcess.Tables(0).Rows(0).Item("SampleSizeDescr") _
                & "|" & Format(dsProcess.Tables(0).Rows(0).Item("SampleSizeQty"), "0")
            ' ------------------------------------------------------------

            ' -- Get Major & Minor Defects Allowed -----------------------
            strQry = " Select Accepted from QualityLevelDtl " & _
                " Where QLHdrID = '" & arrProcessParam(2) & "' " & _
                "           And SampleCode = '" & dsProcess.Tables(0).Rows(0).Item("SampleSizeID") & "' "
            strQry &= "          " & Chr(253) & "            " & _
                " Select Accepted from QualityLevelDtl " & _
                " Where QLHdrID = '" & arrProcessParam(3) & "' " & _
                "           And SampleCode = '" & dsProcess.Tables(0).Rows(0).Item("SampleSizeID") & "' "
            dsProcess = CommonFxn.GetData(strQry)

            ' QL (Major)
            arrReturnValue(0) &= "|"
            If dsProcess.Tables(0).Rows.Count > 0 Then
                arrReturnValue(0) &= Format(dsProcess.Tables(0).Rows(0).Item("Accepted"), "0")
            End If

            ' QL (Minor)
            arrReturnValue(0) &= "|"
            If dsProcess.Tables(1).Rows.Count > 0 Then
                arrReturnValue(0) &= Format(dsProcess.Tables(1).Rows(0).Item("Accepted"), "0")
            End If
            ' ------------------------------------------------------------
        End Sub
#End Region

#Region " Earlier Codes "
        'Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        '    CommonFxn = Session("CommonFxn")

        '    intProcessId = Val(Request("ProcessID"))
        '    arrProcessParam = Split(Replace(Replace(Request("ProcessParam"), "_", " "), "//", "&"), "|")
        '    arrReturnField = Split(Request("ReturnField"), "|")
        '    strFieldPrefix = IIf(Trim(Request("FieldPrefix")) = "", "document.Form1", Request("FieldPrefix"))
        '    If arrReturnField.Length > 0 Then ReDim arrReturnValue(arrReturnField.Length - 1)
        '    'intDtFormat = IIf(CommonFxn.UserPreferences.Item("dateformat") = 2, 2, 1)
        '    intDtFormat = 1
        '    Select Case intProcessId
        '        '    Case 11             'CBM for Item Master
        '            '        CBMItemMaster()
        '            '    Case 12             ' Generate UPC for Item Master
        '            '        UPCItemMaster()
        '            '    Case 112             ' Get UPC For an Item from Item Master
        '            '        GetUPCFromItemMaster()
        '            '    Case 13             'Weight & Composition for Item Master
        '            '        ComputeFabComposition()
        '            '    Case 14             'Weight & Composition for Item Master
        '            '        ComputeYarnComposition()
        '            '    Case 15            'Yarn AddsOn
        '            '        YarnAddsOn()
        '            '    Case 16             ' CAlculating the Ecording Quilting Details for Fabric Particulars
        '            '        EcordingQuilting()
        '            '    Case 17
        '            '        FabricProcessRate()
        '            '    Case 18
        '            '        ProductionRate()  ' For Item Master as well as Costing
        '            '    Case 21             ' Gives level of a product
        '            '        LevelHelp()
        '            '    Case 25             ' Gives Details of an Item
        '            '        PricingItemHelp()
        '            '    Case 30             ' Gives Details of an Priced Item
        '            '        PricingDoneItemHelp()
        '            '    Case 35
        '            '        DefaultCurrency()
        '            '    Case 40
        '            '        SamplingItemHelp()
        '            '    Case 45
        '            '        RecipeLabDipHelp()
        '            '    Case 50
        '            '        MachineDetails()
        '            '    Case 55
        '            '        RecivingItemDtls()
        '            '    Case 60
        '            '        GetYarnDtl()
        '            '    Case 90
        '            '        CheckAppPwd()
        '            '    Case 111
        '            '        CalcWeightofItemFabricsSpec()
        '            '    Case 115
        '            '        CalcPriceforGreigeWidth()


        '    End Select
        'End Sub
        'Private Function CalcWeightofItemFabricsSpec()
        '    Dim strqry As String
        '    strqry = " Select sh.pRowID, sh.SeqNo, sh.FabID, sh.FabWidth, sh.ColorID, sh.Consumption, sh.Remarks, sh.Instruction, " & _
        '        " ISNULL(FH.FabCode,'') As FabCode, " & _
        '        " ISNULL(FH.DesignDescr,'') As FabDesignDescr, ISNULL(FH.TechDescr,'') As FabTechDescr, " & _
        '        " ISNULL(FH.ConstRead,0) As FabRead, ISNULL(FH.ConstEnds,0) As FabEnds, ISNULL(FH.ConstPick,0) As FabPick, " & _
        '        " ISNULL(FH.CountWarp,'') As FabWarp, ISNULL(FH.CountWeft,'') As FabWeft, ISNULL(FH.GSM,0) as FabGSM, " & _
        '        " ISNULL(FH.ComposDescr,'') As FabCompos, ISNULL(FH.FabDescr,'') As FabDescr, " & _
        '        " ISNULL(col.ColorDescr,'') As ColorDescr, 0 as RemoveFlag,  " & _
        '        " IsNull(sh.CutWidth,0) as CutWidth, IsNull(sh.CutLength,0) as CutLength, " & _
        '        " IsNull(gdcutP.Abbrv, '') as CutProduct " & _
        '        " From DBOperation" & Chr(254) & ".dbo.ItemFabSpecHdr sh " & _
        '        " Inner Join DBOperation" & Chr(254) & ".dbo.FabricHdr fh On fh.pRowID = sh.FabID " & _
        '        " left Join DBOperation" & Chr(254) & ".dbo.ColorMst col On col.pRowID = sh.ColorID " & _
        '        " Left Join dbOperation" & Chr(254) & ".dbo.gdProduct gdcutP " & _
        '        "       On gdcutP.pGenRowID = Sh.CutProduct " & _
        '        " Where sh.ItemID = '" & arrProcessParam(0) & "' " & _
        '        " Order by sh.SeqNo Asc "
        '    dsProcess = CommonFxn.GetData(strqry)
        '    dtHelp = dsProcess.Tables(0)
        '    Dim dblWeight As Double
        '    Dim i As Integer
        '    If dtHelp.Rows.Count = 0 Then
        '        arrReturnValue(0) = 0
        '    Else
        '        dblWeight = 0
        '        For i = 0 To dtHelp.Rows.Count - 1
        '            dblWeight = dblWeight + ((dtHelp.Rows(i).Item("FabGSM") * dtHelp.Rows(i).Item("FabWidth")) / 39.37) * dtHelp.Rows(i).Item("Consumption")
        '        Next
        '        arrReturnValue(0) = dblWeight
        '    End If
        'End Function
        'Private Function CheckAppPwd()
        '    Dim strqry As String
        '    Dim i As Integer
        '    Dim strHdr, strLab, strMisc As String
        '    Dim j As Integer
        '    strHdr = CommonFxn.EncrypStr(arrProcessParam(0), arrProcessParam(1), 50)

        '    strqry = "Select * from Usermaster where pUserId='" & CommonFxn.User.ID & "' and ApprovalPassword='" & strHdr & "'"

        '    dsProcess = CommonFxn.GetData(strqry)
        '    dtHelp = dsProcess.Tables(0)
        '    If dtHelp.Rows.Count = 0 Then
        '        arrReturnValue(0) = "False"
        '    Else
        '        arrReturnValue(0) = "True"
        '    End If


        'End Function
        'Private Function GetAvgRate()
        '    Dim strqry As String
        '    Dim i As Integer
        '    Dim strHdr, strLab, strMisc As String
        '    Dim j As Integer

        '    strqry = "Select YHdr.ItemTypeID as FabType, YHdr.ContntDescr, YHdr.CountDescr,    " _
        '            & " YMst.recenable,ISNULL(YF.MainDescr,'') as YrnFormDescr,ISNULL(YT.MainDescr,'') as YrnTypeDescr,  " _
        '            & " ISNULL(MT.MainDescr,'') as MCTypeDescr,YMst.pRowID  as prowid,Ymst.AvgRate as Rate, " _
        '            & "  YMst.YrnForm, YMst.YrnType, YMst.MCType, gct.pgenrowid " _
        '            & " From DBOperation1.dbo.YarnMst YMst   " _
        '            & " Inner join DBOperation1.dbo.YarnHdr YHdr  on YMst.YrnRefID = YHdr.pRowID   " _
        '            & " Left outer join SysMol.dbo.SysData22 YF on YF.MainID = YMst.YrnForm and YF.GenID = '41'   " _
        '            & " Left outer join SysMol.dbo.SysData22 YT on YT.MainID = YMst.YrnType and YT.GenID = '43'   " _
        '            & " Left outer join SysMol.dbo.SysData22 MT on MT.MainID = YMst.MCType and MT.GenID = '44'   " _
        '            & " Left outer join DBOperation1.dbo.gdContents gct on gct.maindescr=YHdr.ContntDescr " _
        '            & " Where YMst.recEnable=1 and  YHdr.ContntDescr = '" & arrProcessParam(0) & "'  " _
        '            & " and YHdr.CountDescr ='" & Replace(arrProcessParam(1), "'", "''") & "' and ISNULL(YF.MainDescr,'') ='" & arrProcessParam(2) & "'  " _
        '            & " and ISNULL(YT.MainDescr,'') ='" & arrProcessParam(3) & "'  " _
        '            & " and ISNULL(MT.MainDescr,'') ='" & arrProcessParam(4) & "' " _
        '            & " Order by YHdr.ContntDescr, YHdr.CountDescr,YrnForm,YrnType,MCTypeDescr,YMst.pRowID "

        '    dsProcess = CommonFxn.GetData(strqry)
        '    dtHelp = dsProcess.Tables(0)
        '    If dtHelp.Rows.Count = 0 Then
        '        strHdr = "0|"
        '    Else
        '        strHdr = dtHelp.Rows(0).Item("rate") & "|" & dtHelp.Rows(0).Item("prowid")
        '    End If

        '    arrReturnValue(0) = strHdr
        'End Function
        'Private Function ValidateGRN()
        '    Dim strqry As String
        '    Dim i As Integer
        '    Dim strHdr, strLab, strMisc As String
        '    Dim j As Integer

        '    If Val(arrProcessParam(2)) = 11 Or Val(arrProcessParam(2)) = 12 Or Val(arrProcessParam(2)) = 13 Or Val(arrProcessParam(2)) = 14 Or Val(arrProcessParam(2)) = 15 Or Val(arrProcessParam(2)) = 16 Or Val(arrProcessParam(2)) = 17 Then
        '        arrProcessParam(1) = IIf(arrProcessParam(1).Length < 15, Left(arrProcessParam(1), 3) & Right("000000000000" & Mid(arrProcessParam(1), 4), 12), arrProcessParam(1))
        '        'Changed by ajay as on Oct,15,2005
        '        'as the in case of edit mode already entered Gate Entry No should be considered 
        '        'strqry = "select  ghdr.prowid,chdr.prowid,gatedate,challNo,ChallDt " _
        '        '& " from dboperation1.dbo.gatehdr ghdr " _
        '        '& "  left join dboperation1.dbo.challanhdr chdr on chdr.challanid= ghdr.gateno " _
        '        '& " where  ghdr.gateno='" & arrProcessParam(1) & "'" & IIf(arrProcessParam(0) <> "", " and ISNULL(chdr.prowid,'') <>'" & arrProcessParam(0) & "'", "")

        '        strqry = "Select  ghdr.pRowid,chdr.pRowid,gatedate,challNo,ChallDt " _
        '        & " From dboperation1.dbo.gatehdr ghdr " _
        '        & " Left join (Select * From dboperation1.dbo.challanhdr chdr " & IIf(arrProcessParam(0) <> "", " Where ISNULL(chdr.prowid,'') <>'" & arrProcessParam(0) & "'", "") & ")" _
        '        & " chdr on chdr.challanid= ghdr.LocGateNo " _
        '        & " Where  ghdr.LocGateNo='" & arrProcessParam(1) & "'"

        '        dsProcess = CommonFxn.GetData(strqry)
        '        dtHelp = dsProcess.Tables(0)
        '        If dtHelp.Rows.Count = 0 Then
        '            strHdr = "Not a correct no.|||"
        '        ElseIf dtHelp.Rows.Count = 1 And dtHelp.Rows(0).Item(1) Is DBNull.Value Then
        '            strHdr = "|" & CommonFxn.DateCheck.DateToString(dtHelp.Rows(0).Item("gatedate"), intDtFormat) & "|" & dtHelp.Rows(0).Item("challNo") & "|" & CommonFxn.DateCheck.DateToString(dtHelp.Rows(0).Item("ChallDt"), intDtFormat)
        '        ElseIf dtHelp.Rows.Count = 1 And Not dtHelp.Rows(0).Item(1) Is DBNull.Value Then
        '            strHdr = "No. already recieved|||"
        '        End If

        '    ElseIf Val(arrProcessParam(2)) = 32 Then
        '        arrProcessParam(1) = IIf(arrProcessParam(1).Length < 10, Left(arrProcessParam(1), 2) & Right("000000000000" & Mid(arrProcessParam(1), 3), 8), arrProcessParam(1))
        '        strqry = "SELECT lchdr.prowid,chdr.prowid " _
        '        & " FROM dbOperation1.dbo.lotcardhdr lchdr  " _
        '        & " left join dboperation1.dbo.challanhdr chdr on chdr.Challanid=lchdr.labcardno " _
        '        & " where labcardno='" & arrProcessParam(1) & "'" & IIf(arrProcessParam(0) <> "", " and isnull(chdr.prowid,'') <>'" & arrProcessParam(0) & "'", "") & " " _
        '        & "  Union " _
        '        & " SELECT Wflch.prowid,chdr.prowid  " _
        '        & " FROM dbOperation1.dbo.WrincleFreeLotCard Wflch " _
        '        & " left join dbOperation1.dbo.challanhdr chdr on chdr.Challanid=Wflch.lotno " _
        '        & " where  Wflch.lotno='" & arrProcessParam(1) & "'" & IIf(arrProcessParam(0) <> "", " and isnull(chdr.prowid,'') <>'" & arrProcessParam(0) & "'", "") & " "

        '    End If
        '    arrReturnValue(0) = strHdr
        'End Function
        'Private Function GetYarnDtl()
        '    Dim strqry As String
        '    Dim i As Integer
        '    strqry = " Select Hdr.ContntDescr, Hdr.CountDescr, Mst.pRowID, Mst.CSP, " & _
        '        " Mst.TPI, Mst.UPAge, S41.MainDescr as YrnForm , S43.MainDescr as YrnType, " & _
        '        " S44.MainDescr as  MCType, S42.maindescr as YrnGrade, Mst.Others, Mst.YarnCode " & _
        '        " From DBOperation" & Chr(254) & ".dbo.YarnMst Mst " & _
        '        " Left Join DBOperation" & Chr(254) & ".dbo.YarnHdr Hdr " & _
        '        "   On Hdr.pRowID = Mst.YrnRefID " & _
        '        " Left join SysData22 S41 " & _
        '        "   On Mst.YrnForm = S41.MainID and S41.GenID='41' " & _
        '        " Left join SysData22 S42 " & _
        '        "   On Mst.YrnGrade = S42.MainID and S42.GenID='42' " & _
        '        " Left join SysData22 S43 " & _
        '        "   On Mst.YrnType = S43.MainID and S43.GenID='43' " & _
        '        " Left join SysData22 S44 " & _
        '        "   On Mst.MCType = S44.MainID and S44.GenID='44' " & _
        '        " Where Mst.pRowID ='" & arrProcessParam(0) & "'"

        '    dsProcess = CommonFxn.GetData(strqry)
        '    Dim strHdr, strLab, strMisc As String
        '    Dim j As Integer
        '    dtHelp = dsProcess.Tables(0)
        '    If arrReturnValue.Length < dtHelp.Columns.Count Then ReDim Preserve arrReturnValue(dtHelp.Columns.Count)
        '    For i = 0 To dtHelp.Columns.Count - 1
        '        strHdr &= dtHelp.Rows(0).Item(i) & "^"
        '    Next
        '    arrReturnValue(0) = strHdr
        'End Function
        'Private Function RecivingItemDtls()
        '    Dim strqry As String
        '    Dim i As Integer
        '    strqry = "select dtl.prowid, hdr.challanno, dtl.itemtypeid, subs.maindescr, convert(varchar(10),dtl.totqty) +' '+isnull(uom.maindescr,'') as totQty," _
        '        & " dtl.fabweight,dtl.fabwidth,dtl.itemType  " _
        '        & " , (case DesignDescr when '' then '' else 'Design Description: '+ DesignDescr+ ', ' end) + " _
        '        & " (case TechDescr when '' then '' else 'Technical Description: '+ TechDescr+ ', ' end) + " _
        '        & " (case Description when '' then '' else 'Description: '+ Description+ ', ' end) + " _
        '        & " (case ColorDescr when '' then '' else 'Color: '+ ColorDescr+ ', ' end) + " _
        '        & " (case sizedescr when '' then '' else 'Size: '+ sizedescr+ ', ' end) + " _
        '        & " (case GSM when '' then '' else 'GSM: '+ GSM+ ', ' end) + " _
        '        & " (case Model when '' then '' else 'Model: '+ Model+ ', ' end) + " _
        '        & " (case Construction when '' then '' else 'Construction: '+ Construction+ ', ' end) +  " _
        '        & " (case FabCount when '' then '' else 'FabCount: '+ FabCount+ ', ' end) + " _
        '        & " (case Composition when '' then '' else 'Composition: '+ Composition+ ', ' end) + " _
        '        & " (case YarnContent when '' then '' else 'Yarn Content: '+ YarnContent+ ', ' end) +  " _
        '        & " (case YarnCount when '' then '' else 'Yarn Count: '+ YarnCount end)  + " _
        '        & " isnull((case Isnull(Yarnform,'') when '' then '' else 'Yarn Form: '+ Gen1.MainDescr end),'')   " _
        '        & "  as Description, 0 as LotCount " _
        '        & "  from dboperation1.dbo.ProcessChallanhdr hdr " _
        '        & " left join dboperation1.dbo.ProcessChallandtl dtl on dtl.chpRowid=hdr.prowid " _
        '        & " left join dboperation1.dbo.genmst subs on subs.pgenrowid=dtl.itemtypeid " _
        '        & " left join dboperation1.dbo.genmst uom on uom.pgenrowid=dtl.uoq " _
        '        & " left join sysmol.dbo.sysdata22 Gen1 on Gen1.mainId=dtl.yarnForm and Gen1.genid='41' " _
        '        & " where dtl.prowid='" & arrProcessParam(0) & "'"

        '    dsProcess = CommonFxn.GetData(strqry)
        '    Dim strHdr, strLab, strMisc As String
        '    Dim j As Integer
        '    dtHelp = dsProcess.Tables(0)
        '    If arrReturnValue.Length < dtHelp.Columns.Count Then ReDim Preserve arrReturnValue(dtHelp.Columns.Count)
        '    For i = 0 To dtHelp.Columns.Count - 1
        '        strHdr &= dtHelp.Rows(0).Item(i) & "^"
        '    Next
        '    arrReturnValue(0) = strHdr
        'End Function
        'Private Sub MachineDetails()
        '    Dim strqry As String
        '    Dim i As Integer
        '    strqry = "select MMst.machinetypeid,MType.maindescr,MMst.machinename" _
        '            & " from dboperation1.dbo.machinecosting MMst " _
        '            & " left join dboperation1.dbo.genmst MType on MType.pGenRowId=MMst.Machinetypeid " _
        '            & " where prowid='" & arrProcessParam(0) & "'"

        '    dsProcess = CommonFxn.GetData(strqry)
        '    Dim strHdr, strLab, strMisc As String
        '    Dim j As Integer
        '    dtHelp = dsProcess.Tables(0)
        '    If arrReturnValue.Length < dtHelp.Columns.Count Then ReDim Preserve arrReturnValue(dtHelp.Columns.Count)
        '    For i = 0 To dtHelp.Columns.Count - 1
        '        strHdr &= dtHelp.Rows(0).Item(i) & "^"
        '    Next
        '    arrReturnValue(0) = strHdr
        'End Sub
        'Private Sub RecipeLabDipHelp()
        '    Dim strQry As String
        '    Dim i As Integer

        '    strQry = " Select substring(lab.pRowID,0,3)+convert(varchar,convert(int,substring(lab.pRowID,3,10))) as LabDipNo, " _
        '        & " Gen.MainDescr as Substrate, Lab.ShadeDescr as ShadeDescr, " & _
        '        " Gendpth.MainDescr as depth, Isnull(Um.Username,'') as AppUser, " & _
        '        " Cdr.pRowID, lab.pRowID as labdtlID, Lab.ShadeID as ShadeID, " & _
        '        " Cdr.DepthID, " & _
        '        " Customer = IsNull((Case Asso.Abbrv When '' then Asso.displayName else Asso.Abbrv end ),''), " & _
        '        " IsNull(Cdr.CustID,'') as CustID " _
        '        & " From dboperation" & Chr(254) & ".dbo.LabDipDtl lab " _
        '        & " Left join dboperation" & Chr(254) & ".dbo.CDRHdr cdr " & _
        '        "       On Cdr.pRowID = lab.CDRhdrID " & _
        '        " Left Join dboperation" & Chr(254) & ".dbo.AssoHeader Asso " & _
        '        "       On Asso.pRowID = Cdr.CustID " & _
        '        " Left join dboperation" & Chr(254) & ".dbo.Genmst gen " & _
        '        "       On gen.pGenrowID = cdr.subsID " _
        '        & " Left join dboperation" & Chr(254) & ".dbo.Genmst gendpth " & _
        '        "       On gendpth.pGenrowID=Cdr.depthID " _
        '        & " Left join dboperation" & Chr(254) & ".dbo.UserMaster Um " & _
        '        "       On lab.appUser=um.pUserID where(lab.Apprequest = 1) " _
        '        & " And Cdr.SubsID is not null " & _
        '        "   And lab.pRowID='" & arrProcessParam(0) & "'"

        '    dsProcess = CommonFxn.GetData(strQry)
        '    Dim strHdr As String
        '    dtHelp = dsProcess.Tables(0)
        '    If arrReturnValue.Length < dtHelp.Columns.Count Then ReDim Preserve arrReturnValue(dtHelp.Columns.Count)
        '    For i = 0 To dtHelp.Columns.Count - 1
        '        strHdr &= dtHelp.Rows(0).Item(i) & "^"
        '    Next
        '    arrReturnValue(0) = strHdr
        'End Sub
        'Private Sub SamplingItemHelp()
        '    Dim strqry As String
        '    Dim i As Integer
        '    strqry = "select isnull(dtl.itemid,'') as itemid,isnull(itm.itemno,'') as itemNo," _
        '            & " isnull(dtl.designDescr,gdDn.maindescr) as DesignDescr," _
        '            & " isnull(dtl.ModelDescr,gdMl.maindescr) as ModelDescr,  " _
        '            & " isnull(gdPt.maindescr,'') as ProductDescr,  " _
        '            & "isnull(dtl.SizeDescr,gdSz.maindescr) as SizeDescr," _
        '            & " isnull(dtl.ProdId,'') as ProdId,isnull(dtl.ModelId,'') as ModelId," _
        '            & " isnull(dtl.DesignId,'') as DesignId,isnull(dtl.SizeId,'') as SizeId," _
        '            & " dtl.tgtprice from dboperation1.dbo.rqstdtl dtl" _
        '            & " left join dboperation1.dbo.rqstHdr Hdr on hdr.prowid=dtl.srId" _
        '            & " left join  dboperation1.dbo.assoheader cust on cust.prowid=hdr.custid  " _
        '            & " left join  dboperation1.dbo.Itemmst itm on itm.prowid=Dtl.itemid  " _
        '            & " left join  dboperation1.dbo.gdProduct gdPt on gdPt.pgenrowid=dtl.Prodid  " _
        '            & " left join  dboperation1.dbo.gdDesign gdDn on gdDn.pgenrowid=dtl.DesignId" _
        '            & " left join  dboperation1.dbo.gdModel gdMl on gdMl.pgenrowid=dtl.ModelID  " _
        '            & "  left join  dboperation1.dbo.gdSize gdSz on gdSz.pgenrowid=dtl.sizeID  " _
        '            & " where dtl.prowid='" & arrProcessParam(0) & "'"

        '    dsProcess = CommonFxn.GetData(strqry)
        '    Dim strHdr, strLab, strMisc As String
        '    Dim j As Integer
        '    dtHelp = dsProcess.Tables(0)
        '    If arrReturnValue.Length < dtHelp.Columns.Count Then ReDim Preserve arrReturnValue(dtHelp.Columns.Count)
        '    For i = 0 To dtHelp.Columns.Count - 1
        '        strHdr &= dtHelp.Rows(0).Item(i) & "^"
        '    Next
        '    arrReturnValue(0) = strHdr

        'End Sub
        'Private Sub ProductionRate()

        '    Dim strQry, strPrice As String
        '    Dim i As Integer
        '    Dim arrTemp(), arrTempP(), arrTempS(), arrTempM() As String
        '    arrTemp = Split(arrProcessParam(1), "-")
        '    arrTempP = Split(arrProcessParam(2), "~")
        '    arrTempS = Split(arrProcessParam(3), "~")
        '    arrTempM = Split(arrProcessParam(4), "~")
        '    For i = 0 To arrProcessParam(0) - 1
        '        strQry = " Select 1 as Priority, IsNull(pDtl.Price,0) as Price, pHdr.EffectDt  " & _
        '            " From dbOperation" & Chr(254) & ".dbo.ProcRateHdr pHdr    " & _
        '            " Inner Join dbOperation" & Chr(254) & ".dbo.ProcRateMP pDtl " & _
        '            "   On pHdr.pRowID = pDtl.ProcRateHdrID " & _
        '            "   And PDtl.ProductID = '" & arrTempP(i) & "' " & _
        '            "   And ModelID ='" & arrTempM(i) & "' " & _
        '            "   And SizeID = '" & arrTempS(i) & "' " & _
        '            " Where  pHdr.ProcForID = '30' " & _
        '            " And pHdr.RateListID = (Case 0 When '0' Then '" & arrTemp(0) & "'  Else '0' End) " & _
        '            " And pHdr.EffectDt < DateAdd(day,1,getdate()) " & _
        '            " And pHdr.recEnable = 1 And pHdr.Status = 2 " & _
        '            " UNION " & _
        '            " Select 2 as Priority, IsNull(pDtl.Price,0) as Price, pHdr.EffectDt  " & _
        '            " From dbOperation" & Chr(254) & ".dbo.ProcRateHdr pHdr    " & _
        '            " Inner Join dbOperation" & Chr(254) & ".dbo.ProcRateMP pDtl " & _
        '            "   On pHdr.pRowID = pDtl.ProcRateHdrID " & _
        '            "   And PDtl.ProductID = '" & arrTempP(i) & "' " & _
        '            "   And ModelID is null " & _
        '            "   And SizeID = '" & arrTempS(i) & "' " & _
        '            " Where  pHdr.ProcForID = '30' " & _
        '            " And pHdr.RateListID = (Case 0 When '0' Then '" & arrTemp(0) & "'  Else '0' End) " & _
        '            " And pHdr.EffectDt < DateAdd(day,1,getdate()) " & _
        '            " And pHdr.recEnable = 1 And pHdr.Status = 2 " & _
        '            " UNION " & _
        '            " Select 3 as Priority, IsNull(pDtl.Price,0) as Price, pHdr.EffectDt  " & _
        '            " From dbOperation1.dbo.ProcRateHdr pHdr    " & _
        '            " Inner Join dbOperation1.dbo.ProcRateMP pDtl " & _
        '            "   On pHdr.pRowID = pDtl.ProcRateHdrID " & _
        '            "   And PDtl.ProductID = '" & arrTempP(i) & "' " & _
        '            "   And ModelId ='" & arrTempM(i) & "' " & _
        '            "   And SizeID is null " & _
        '            " Where  pHdr.ProcForID = '30' " & _
        '            " And pHdr.RateListID = (Case 0 When '0' Then '" & arrTemp(0) & "'  Else '0' End) " & _
        '            " And pHdr.EffectDt < DateAdd(day,1,getdate()) " & _
        '            " And pHdr.recEnable = 1 And pHdr.Status = 2 " & _
        '            " UNION " & _
        '            " Select 4 as Priority, IsNull(pDtl.Price,0) as Price, pHdr.EffectDt  " & _
        '            " From dbOperation1.dbo.ProcRateHdr pHdr    " & _
        '            " Inner Join dbOperation1.dbo.ProcRateMP pDtl " & _
        '            "   On pHdr.pRowID = pDtl.ProcRateHdrID " & _
        '            "   And PDtl.ProductID = '" & arrTempP(i) & "' " & _
        '            "   And ModelId is null " & _
        '            "   And SizeID is null " & _
        '            " Where  pHdr.ProcForID = '30' " & _
        '            " And pHdr.RateListID = (Case 0 When '0' Then '" & arrTemp(0) & "'  Else '0' End) " & _
        '            " And pHdr.EffectDt < DateAdd(day,1,getdate()) " & _
        '            " And pHdr.recEnable = 1 And pHdr.Status = 2 " & _
        '            " Order By pHdr.EffectDt Desc, Priority Asc"
        '        dsProcess = CommonFxn.GetData(strQry)
        '        dtHelp = dsProcess.Tables(0)
        '        If dtHelp.Rows.Count > 0 Then
        '            strPrice = IIf(i = 0, "", strPrice & "|") & dtHelp.Rows(0).Item("Price")
        '        Else
        '            strPrice = IIf(i = 0, "", strPrice & "|") & "0"
        '        End If

        '    Next
        '    arrReturnValue(0) = strPrice

        'End Sub
        'Private Sub DefaultCurrency()
        '    Dim strqry As String
        '    Dim i As Integer

        '    strqry = "select currency ,cur.maindescr as CurrencyName, cur.abbrv,numval1 as rate,numval6 as ConvRate,Ahdr.countryid,Ahdr.BuyCommPage ,Ahdr.SalesCommPage  " _
        '           & " from dboperation" & Chr(254) & ".dbo.assotermremark hdr " _
        '           & " left join dboperation" & Chr(254) & ".dbo.gdcurrency cur on cur.pgenrowid=hdr.currency " _
        '           & " left join dboperation1.dbo.AssoHeader Ahdr on Ahdr.pRowId=hdr.assoid " _
        '           & " where hdr.assoid='" & arrProcessParam(0) & "'"
        '    dsProcess = CommonFxn.GetData(strqry)
        '    Dim strHdr, strLab, strMisc As String
        '    Dim j As Integer
        '    dtHelp = dsProcess.Tables(0)
        '    If dtHelp.Rows.Count > 0 Then
        '        If arrReturnValue.Length < 1 Then ReDim Preserve arrReturnValue(1)
        '        arrReturnValue(0) = dtHelp.Rows(0).Item("CurrencyName") & "-" & dtHelp.Rows(0).Item("Currency") & "-" & dtHelp.Rows(0).Item("rate") & "-" & dtHelp.Rows(0).Item("abbrv") & "-" & dtHelp.Rows(0).Item("ConvRate") & "-" & dtHelp.Rows(0).Item("CountryId") & "-" & dtHelp.Rows(0).Item("BuyCommPage") & "-" & dtHelp.Rows(0).Item("SalesCommPage")
        '    Else
        '        arrReturnValue(0) = "--0--0-0"
        '    End If

        'End Sub
        'Private Sub PricingDoneItemHelp()
        '    Dim strqry As String
        '    Dim i As Integer
        '    strqry = "select hdr.pRowID,hdr.AssoID,hdr.SRID,hdr.SRDtlID,hdr.MadeupID,hdr.MadeupDtlID," _
        '           & " hdr.RefPricingID,hdr.PricingID,hdr.PricingDate,hdr.CostRequest,hdr.LocID,hdr.ItemId,hdr.DesignID," _
        '           & " DesignDescr, hdr.ProductID, hdr.ModelID, hdr.ModelDescr, hdr.SizeID, hdr.SizeDescr, hdr.CBM, hdr.CBMId, " _
        '           & " hdr.ProductType, hdr.LabCost, hdr.CurrID, hdr.ConvRate, hdr.ManufactureCost, hdr.MiscCost, hdr.FobInr, " _
        '           & " hdr.SuggestedFOB, hdr.SlabID, hdr.SlabRate, hdr.FrtID, hdr.FrtPiece, hdr.CntType, hdr.FrtAmt, hdr.HndlngAmt, " _
        '           & " hdr.DutyID, hdr.DutyAmt, hdr.DutyOn, hdr.DutyPage, hdr.Rework, hdr.CommCost, hdr.PCost, hdr.LandedCost, hdr.QCost, " _
        '           & " hdr.TgtPrice, hdr.Status, hdr.CompleteDate, hdr.ApproveDate, hdr.ArchiveDate, hdr.QuotedDate, " _
        '           & " hdr.RequestedBy, hdr.MinOrder, hdr.RequestRef, hdr.DlrConvRate, hdr.recDirty, hdr.recEnable, hdr.recUser, " _
        '           & " hdr.recDt, hdr.ItemType,gpt.maindescr as productdescr,um.username,hdr.ItemLookPC,hdr.CountryPC,hdr.ProductPC,hdr.StoreCategoryPC,hdr.ItemLookid  from " _
        '           & " dboperation" & Chr(254) & ".dbo.pricinghdr hdr" _
        '           & " left join dboperation" & Chr(254) & ".dbo.gdproduct gpt on gpt.pgenrowid=hdr.productid left join UserMaster UM on Um.pUserId=hdr.recUser  where hdr.prowid='" & arrProcessParam(0) & "'" _
        '           & "                                " & Chr(253) & "                      " _
        '           & " select * from dboperation" & Chr(254) & ".dbo.pricingLab   where pricingid='" & arrProcessParam(0) & "' " _
        '           & "                                " & Chr(253) & "                      " _
        '           & " select misc.*,sys.numval1 as xFunction from dboperation" & Chr(254) & ".dbo.pricingMisc Misc " _
        '           & " left join sysdata22 sys on sys.genid=Misc.genid and sys.mainid=Misc.miscid " _
        '           & " where Misc.pricingId= '" & arrProcessParam(0) & "' order by misc.genid,miscid"

        '    dsProcess = CommonFxn.GetData(strqry)
        '    Dim strHdr, strLab, strMisc As String
        '    Dim j As Integer
        '    dtHelp = dsProcess.Tables(0)
        '    If arrReturnValue.Length < dtHelp.Columns.Count Then ReDim Preserve arrReturnValue(dtHelp.Columns.Count)
        '    For i = 0 To dtHelp.Columns.Count - 1
        '        strHdr &= dtHelp.Rows(0).Item(i) & "^"
        '    Next
        '    dtHelp = dsProcess.Tables(1)
        '    ReDim arrReturnValue(dtHelp.Columns.Count)
        '    For j = 0 To dtHelp.Rows.Count - 1
        '        For i = 0 To dtHelp.Columns.Count - 1
        '            strLab &= dtHelp.Rows(j).Item(i) & "^"
        '        Next
        '        strLab &= "!"
        '    Next
        '    dtHelp = dsProcess.Tables(2)
        '    ReDim arrReturnValue(dtHelp.Columns.Count)
        '    For j = 0 To dtHelp.Rows.Count - 1
        '        For i = 0 To dtHelp.Columns.Count - 1
        '            strMisc &= dtHelp.Rows(j).Item(i) & "^"
        '        Next
        '        strMisc &= "!"
        '    Next
        '    arrReturnValue(0) = strHdr & "~" & strLab & "~" & strMisc

        'End Sub
        'Private Sub PricingItemHelp()
        '    Dim strqry As String
        '    Dim i As Integer
        '    strqry = "select distinct itmmst.ItemNo as ItemCode, " _
        '            & " isnull(dmst.maindescr,'') as Design, " _
        '            & " isnull(Mmst.subdescr,'') as Model, " _
        '            & " isnull(Pmst.maindescr,'') as Product, " _
        '            & " isnull(sizemst.subDescr,'') as SizeDescr, " _
        '            & " itmmst.Prodid,itmmst.Modelid,itmmst.Designid, itmmst.SizeID, " _
        '            & " itmmst.ProdTypeId,itmmst.CBM,isnull(costsheetrefid,0) as manufcost " _
        '            & " from Dboperation" & Chr(254) & ".dbo.itemmst itmmst " _
        '            & " Left join Dboperation" & Chr(254) & ".dbo.gddesign dmst on dmst.pGenRowID =itmmst.DesignID  " _
        '            & " Left join Dboperation" & Chr(254) & ".dbo.gdModel Mmst on Mmst.pGenRowID =itmmst.ModelID  " _
        '            & " Left join Dboperation" & Chr(254) & ".dbo.gdsize sizemst on sizemst.pGenRowID =itmmst.SizeID  " _
        '            & " Left join Dboperation" & Chr(254) & ".dbo.gdProduct Pmst on pmst.pGenRowID =itmmst.ProdID  " _
        '            & " where itmmst.pRowid='" & arrProcessParam(0) & "'" '''change query when costing ready
        '    dsProcess = CommonFxn.GetData(strqry)
        '    dtHelp = dsProcess.Tables(0)
        '    If arrReturnValue.Length < dtHelp.Columns.Count Then ReDim Preserve arrReturnValue(dtHelp.Columns.Count)
        '    For i = 0 To dtHelp.Columns.Count - 1
        '        arrReturnValue(0) &= dtHelp.Rows(0).Item(i) & "|"
        '    Next
        'End Sub
        'Private Sub LevelHelp()   ''''''''''''''needs changes
        '    Dim strQry As String
        '    Dim BaseVal As Double
        '    Dim strOVals As String
        '    If arrProcessParam.Length < 4 Then ReDim Preserve arrProcessParam(4) : arrProcessParam(3) = ""
        '    strQry = " select isnull(ctry.numval2+stcat.numval2+ilook.numval2+prd.numval2,0) as totalval,ilook.pgenrowid, " _
        '            & " CTRY.numval2 as ctryPC,stcat.numval2 as CatPC,ilook.numval2 as IlookPC," _
        '            & " prd.numval2 as prdPC , ilook.maindescr as  ilookmaindescr " _
        '            & " from dboperation1.dbo.assoHeader hdr " _
        '            & " left join  dboperation1.dbo.genmst ctry on ctry.pgenrowid=hdr.countryid " _
        '            & " left join  dboperation1.dbo.genmst aclas on aclas.pgenrowid=hdr.classId " _
        '            & " left join  dboperation1.dbo.genmst stcat on stcat.pgenrowid=aclas.chrval1 " _
        '            & " left join  dboperation1.dbo.genmst ilook on ilook.genid='860' and " & IIf(arrProcessParam(3) = "", "ilook.numval1=1", "ilook.pgenrowid='" & arrProcessParam(3) & "'") & _
        '              " left join  dboperation1.dbo.genmst prd on prd.pgenrowid='" & arrProcessParam(0) & "'" _
        '            & " where hdr.prowid='" & arrProcessParam(1) & "'"
        '    dsProcess = CommonFxn.GetData(strQry)
        '    BaseVal = dsProcess.Tables(0).Rows(0).Item(0)
        '    strOVals = dsProcess.Tables(0).Rows(0).Item(0) & "|" & dsProcess.Tables(0).Rows(0).Item(1) & "|" & dsProcess.Tables(0).Rows(0).Item("ctryPC") & "|" & dsProcess.Tables(0).Rows(0).Item("CatPC") & "|" & dsProcess.Tables(0).Rows(0).Item("IlookPC") & "|" & dsProcess.Tables(0).Rows(0).Item("PrdPC") & "|" & dsProcess.Tables(0).Rows(0).Item("ilookmaindescr")
        '    strQry = " select top 1 pgenrowid  from dboperation1.dbo.genmst where genid=270 and numval2>=" & dsProcess.Tables(0).Rows(0).Item(0) & _
        '             "                                  " & Chr(253) & "                            " _
        '             & " select duty.pGenrowID+'|'+convert(varchar,duty.numval1) +'|'+convert(varchar,duty.numval2) as  Returnvalues " _
        '             & " from dboperation1.dbo.genmst duty inner join dboperation1.dbo.gdCountry ctry on ctry.pgenrowid=duty.mainid " _
        '             & " where duty.genid=365 and duty.chrval1='" & arrProcessParam(0) & "' and  ctry.pgenrowid='" & arrProcessParam(2) & "'" _
        '             & "                                " & Chr(253) & "                              " _
        '             & " select top 1 pgenrowid  from dboperation1.dbo.genmst where genid=270 and numval2<=" & dsProcess.Tables(0).Rows(0).Item(0) & " order by numval2 desc"
        '    dsProcess = CommonFxn.GetData(strQry)
        '    dtHelp = dsProcess.Tables(0)
        '    If dtHelp.Rows.Count > 0 Then
        '        arrReturnValue(0) = dtHelp.Rows(0).Item("pGenrowid")
        '    Else
        '        arrReturnValue(0) = dsProcess.Tables(2).Rows(0).Item("pGenrowid")
        '    End If
        '    If dsProcess.Tables(1).Rows.Count > 0 Then
        '        arrReturnValue(0) = arrReturnValue(0) & "~" & dsProcess.Tables(1).Rows(0).Item("Returnvalues") & "~" & strOVals
        '    Else
        '        arrReturnValue(0) = arrReturnValue(0) & "~|0|0" & "~" & strOVals
        '    End If

        'End Sub
        'Private Sub FabricProcessRate()
        '    Dim strQry As String

        '    strQry = " Select ((Price * 39.37)/ FabWidth) as Cost " & _
        '        " From dbOperation" & Chr(254) & ".dbo.Fabricwidth " & _
        '        " Where FabID = '" & arrProcessParam(0) & "' "

        '    dsProcess = CommonFxn.GetData(strQry)
        '    dtHelp = dsProcess.Tables(0)
        '    If dtHelp.Rows.Count > 0 Then
        '        arrReturnValue(0) = dtHelp.Rows(0).Item("Cost")
        '    End If

        'End Sub
        'Private Sub EcordingQuilting()
        '    Dim strQry As String

        '    strQry = " Select IsNull(EC.ProductionperHour,0) as ProductionperHour, " & _
        '        " IsNull(EC.WarpShrinkage,0) as WarpShrinkage, " & _
        '        " IsNull(EC.WeftShrinkage,0) as WeftShrinkage, IsNull(EC.Wastage,0) as Wastage ," & _
        '        " gd.MainDescr as Design , gd.pgenRowID as DesignID" & _
        '        " From dbOperation" & Chr(254) & ".dbo.gdEcordingQuiltingDesign gd " & _
        '        " Left Join dbOperation" & Chr(254) & ".dbo. EcordingDesignProfile EC" & _
        '        " On gd.pGenRowID=EC.EcordDesignID And " & _
        '        " EC.ProcessID " & IIf(arrProcessParam(1) = "0", "is Null", "='" & arrProcessParam(1) & "'") & " " & _
        '        " Where gd.pGenRowID = '" & arrProcessParam(0) & "' "

        '    dsProcess = CommonFxn.GetData(strQry)
        '    dtHelp = dsProcess.Tables(0)
        '    If dtHelp.Rows.Count > 0 Then
        '        arrReturnValue(0) = dtHelp.Rows(0).Item("ProductionperHour")
        '        arrReturnValue(1) = dtHelp.Rows(0).Item("WarpShrinkage")
        '        arrReturnValue(2) = dtHelp.Rows(0).Item("WeftShrinkage")
        '        arrReturnValue(3) = dtHelp.Rows(0).Item("Wastage")
        '        'arrReturnValue(4) = dtHelp.Rows(0).Item("Design")
        '        'arrReturnValue(5) = dtHelp.Rows(0).Item("DesignID")
        '    End If

        'End Sub
        'Private Sub YarnAddsOn()
        '    Dim strQry As String

        '    If arrProcessParam(0) = "1" Then
        '        strQry = "select Rate " & _
        '            " From dbOperation" & Chr(254) & ".dbo.yarnhdr " & _
        '            " Where " & _
        '            " contntDescr='" & Replace(arrProcessParam(1), "'", "''") & "' and " & _
        '            " CountDescr='" & Replace(arrProcessParam(2), "'", "''") & "'"

        '        dsProcess = CommonFxn.GetData(strQry)
        '        dtHelp = dsProcess.Tables(0)
        '        If dtHelp.Rows.Count > 0 Then
        '            arrReturnValue(0) = dtHelp.Rows(0).Item("Rate")
        '        Else
        '            arrReturnValue(0) = 0
        '        End If
        '    Else
        '        Dim arrTemp() As String
        '        arrTemp = Split(arrProcessParam(4), "-")

        '        strQry = "select d.Price,d.WastageWarpPage " & _
        '            " From dbOperation" & Chr(254) & ".dbo.ProcRateDtl d, " & _
        '            " dbOperation" & Chr(254) & ".dbo.ProcRateHdr h " & _
        '            " Where h.pRowID=d.ProcRateHdrID and " & _
        '            " h.effectDt<=getdate() and h.recEnable=1 and " & _
        '            " h.ProcForID='10' and d.DepthID is null and d.ProcessTypeId='" & arrTemp(0) & "' " & _
        '            " And d.ProcessID " & IIf(arrTemp(1) = "0", " is null", "='" & arrTemp(1) & "'") & " " & _
        '            " and d.SlabID='0000' and h.status= 2 and h.GSM= " & IIf(Trim(arrProcessParam(5)) = "HN", "0", "1") & " " & _
        '            " and h.RateListID in (select yh.YrnGrpID   " & _
        '            " From dbOperation" & Chr(254) & ".dbo.YarnHdr yh " & _
        '            " left join dbOperation1.dbo.YarnMst ym on  ym.yrnrefid=yh.prowid " & _
        '            " Where yh.contntDescr='" & Replace(arrProcessParam(1), "'", "''") & "' and " & _
        '            " yh.CountDescr='" & Replace(arrProcessParam(2), "'", "''") & "' and " & _
        '            " ym.YrnForm='" & Replace(arrProcessParam(5), "'", "''") & "') " & _
        '            " Order by h.effectDt desc "
        '        dsProcess = CommonFxn.GetData(strQry)
        '        dtHelp = dsProcess.Tables(0)
        '        If dtHelp.Rows.Count > 0 Then
        '            arrReturnValue(0) = dtHelp.Rows(0).Item("Price")
        '            arrReturnValue(1) = dtHelp.Rows(0).Item("WastageWarpPage")
        '        Else
        '            arrReturnValue(0) = 0
        '            arrReturnValue(1) = 0
        '        End If
        '    End If
        'End Sub
        'Private Sub ComputeYarnComposition()
        '    Dim strQry As String
        '    Dim i, intVal As Integer
        '    Dim intTotWtVal As Integer
        '    Dim strRetVal, arrVal() As String
        '    Dim drTemp As DataRow
        '    'If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Exit Sub

        '    strQry = " Select ContntDescr, ContntID, Sum(ContntQty) as FabricWt, 0.00 As TotYarnCon " & _
        '        " From dboperation" & Chr(254) & ".dbo.ItemWvYrn " & _
        '        " Where ItemID='" & arrProcessParam(0) & "' " & _
        '        " Group by ContntID, ContntDescr " & _
        '        " Order by FabricWt Desc, ContntID "
        '    dsProcess = CommonFxn.GetData(strQry)

        '    dtHelp = dsProcess.Tables(0)
        '    If dtHelp.Rows.Count > 0 Then
        '        For i = 0 To dtHelp.Rows.Count - 1
        '            intTotWtVal += dtHelp.Rows(i).Item("FabricWt")
        '        Next
        '        For i = 0 To dtHelp.Rows.Count - 1
        '            If i = dtHelp.Rows.Count - 1 Then
        '                dtHelp.Rows(i).Item("TotYarnCon") = 100 - intVal
        '            Else
        '                dtHelp.Rows(i).Item("TotYarnCon") = System.Math.Round((dtHelp.Rows(i).Item("FabricWt") / intTotWtVal) * 100, 0)
        '            End If
        '            intVal = intVal + dtHelp.Rows(i).Item("TotYarnCon")
        '        Next
        '    End If
        '    arrReturnValue(0) = intTotWtVal
        '    For i = 0 To dtHelp.Rows.Count - 1
        '        If dtHelp.Rows(i).Item("TotYarnCon") <> 0 Then
        '            strRetVal &= IIf(Trim(strRetVal) = "", "", ", ") & dtHelp.Rows(i).Item("TotYarnCon") & "% " & dtHelp.Rows(i).Item("ContntDescr")
        '        End If
        '    Next
        '    arrReturnValue(1) = strRetVal
        'End Sub
        'Private Sub ComputeFabComposition()
        '    Dim strQry As String
        '    Dim i, intVal As Integer
        '    Dim intTotWtVal As Integer
        '    Dim strRetVal, arrVal() As String
        '    Dim drTemp As DataRow
        '    'If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Exit Sub

        '    strQry = " Select IsNull(FDtl.ContentID,'') as ContentID, " & _
        '        " IsNull(gdCont.MainDescr,'') As ContentDescr, " & _
        '        " IsNull(sum((Fhdr.GSM * Itm.FabWidth * Itm.Consumption * FDtl.ContentAge)/(39.37*100)),0) As FabricWt " & _
        '        " , 0 as TotFabCon from dboperation" & Chr(254) & ".dbo.ItemFabSpecHdr Itm " & _
        '        " Left join dboperation" & Chr(254) & ".dbo.FabricContntDtl FDtl " & _
        '        "       On FDtl.Fabid=Itm.FabID " & _
        '        " Left join dboperation" & Chr(254) & ".dbo.FabricHdr Fhdr " & _
        '        "       On Itm.FabID=FHdr.pRowID " & _
        '        " Left Join dboperation" & Chr(254) & ".dbo.gdContents gdCont " & _
        '        "       On gdcont.pGenRowID=FDtl.ContentID " & _
        '        " Where Itm.ItemID='" & arrProcessParam(0) & "' group by FDtl.ContentID,gdCont.MainDescr " & _
        '        " Order by FabricWt Desc, FDtl.ContentID "

        '    dsProcess = CommonFxn.GetData(strQry)
        '    dtHelp = dsProcess.Tables(0)
        '    If dtHelp.Rows.Count > 0 Then
        '        For i = 0 To dtHelp.Rows.Count - 1
        '            intTotWtVal += dtHelp.Rows(i).Item("FabricWt")
        '        Next
        '        For i = 0 To dtHelp.Rows.Count - 1
        '            If i = dtHelp.Rows.Count - 1 Then
        '                dtHelp.Rows(i).Item("TotFabCon") = 100 - intVal
        '            Else
        '                dtHelp.Rows(i).Item("TotFabCon") = (dtHelp.Rows(i).Item("FabricWt") / intTotWtVal) * 100
        '            End If
        '            intVal = intVal + dtHelp.Rows(i).Item("TotFabCon")
        '        Next
        '    End If
        '    arrReturnValue(0) = intTotWtVal
        '    For i = 0 To dtHelp.Rows.Count - 1
        '        If dtHelp.Rows(i).Item("TotFabCon") <> 0 Then
        '            strRetVal &= IIf(Trim(strRetVal) = "", "", ", ") & dtHelp.Rows(i).Item("TotFabCon") & "% " & dtHelp.Rows(i).Item("ContentDescr")
        '        End If
        '    Next
        '    arrReturnValue(1) = strRetVal
        '    'CommonFxn.ExecuteQuery("Commit Tran")
        'End Sub
        'Private Sub GetUPCFromItemMaster()
        '    Dim strQry As String
        '    Dim i As Integer

        '    strQry = "Update dbOperation" & Chr(254) & ".dbo.ItemMst " & _
        '" Set UPCCode = '" & arrReturnValue(0) & "' " & _
        '" where pRowID= '" & arrProcessParam(0) & "' "

        '    strQry = "SELECT ISNULL(UPCCode,'') AS UPCCode " & _
        '        " FROM dboperation" & Chr(254) & ".dbo.ItemMst " & _
        '        " where pRowID= '" & arrProcessParam(0) & "' "
        '    dsProcess = CommonFxn.GetData(strQry)

        '    If dsProcess.Tables(0).Rows.Count < 1 Then
        '        arrReturnValue(0) = "NA"
        '    ElseIf Trim(dsProcess.Tables(0).Rows(0).Item("UPCCode")) <> "" Then
        '        arrReturnValue(0) = dsProcess.Tables(0).Rows(0).Item("UPCCode")
        '    Else
        '        UPCItemMaster()
        '    End If
        'End Sub
        'Private Sub UPCItemMaster()
        '    Dim strQry As String
        '    Dim i As Integer

        '    If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Exit Sub

        '    strQry = "SELECT Top 1 Prefix, LastNo FROM " & _
        '        " dboperation" & Chr(254) & ".dbo.defUPCNO where recEnable = 1 " & _
        '        " And LastNo < 99999 order by recDt Asc "
        '    dsProcess = CommonFxn.GetData(strQry)
        '    dtHelp = dsProcess.Tables(0)
        '    If dtHelp.Rows.Count > 0 Then
        '        arrReturnValue(0) = GetBarCode(Trim(dtHelp.Rows(0).Item("Prefix")), dtHelp.Rows(0).Item("LastNo") + 1)
        '        'Trim(dtHelp.Rows(0).Item("Prefix")) & dtHelp.Rows(0).Item("LastNo") + 1
        '        strQry = "Update dboperation" & Chr(254) & ".dbo.defUPCNo " & _
        '            " set LastNo= '" & (dtHelp.Rows(0).Item("LastNo") + 1) & "' " & _
        '            " where Prefix = '" & dtHelp.Rows(0).Item("Prefix") & "'"
        '        If CommonFxn.ExecuteQuery(strQry, dtHelp.Rows(0).Item("Prefix"), "Updation of UPC NO", "UPCNO") < 0 Then
        '            CommonFxn.ExecuteQuery("RollBack Tran")
        '        End If
        '    Else
        '        arrReturnValue(0) = "UPC not Available"
        '    End If

        '    strQry = "Update dbOperation" & Chr(254) & ".dbo.ItemMst " & _
        '        " Set UPCCode = '" & arrReturnValue(0) & "' " & _
        '        " where pRowID= '" & arrProcessParam(0) & "' "
        '    If CommonFxn.ExecuteQuery(strQry, arrProcessParam(0), "Updation", "Item Master") < 0 Then
        '        CommonFxn.ExecuteQuery("RollBack Tran")
        '    End If

        '    CommonFxn.ExecuteQuery("Commit Tran")
        'End Sub
        'Private Function GetBarCode(ByVal CoBarCode As String, ByVal lnBarSr As String)
        '    Dim lcBarCode As String
        '    Dim i, lnEvenSum, lnOddSum, lnCheckSum, lnCodeSum As Integer
        '    '    PARA(lnBarSr)
        '    lcBarCode = Left(Trim(CoBarCode) & "000000", 6) + Right("00000" + Trim(lnBarSr), 5)
        '    '        lnOddSum, lnEvenSum
        '    For i = 1 To 11
        '        If i Mod 2 = 0 Then
        '            lnEvenSum = lnEvenSum + Val(Mid(lcBarCode, i, 1))
        '        Else
        '            lnOddSum = lnOddSum + Val(Mid(lcBarCode, i, 1))
        '        End If
        '    Next
        '    lnCodeSum = (lnOddSum * 3) + lnEvenSum
        '    lnCheckSum = 10 - (lnCodeSum Mod 10)
        '    lnCheckSum = IIf(lnCheckSum > 9, 0, lnCheckSum)
        '    lcBarCode = lcBarCode & Format(lnCheckSum, "0")
        '    Return lcBarCode
        'End Function
        'Private Sub CBMItemMaster()
        '    Dim strQry As String
        '    Dim i, intValidSize As Integer

        '    strQry = " Select numval1 from dboperation" & Chr(254) & ".dbo.gdProduct " & _
        '        " where pGenRowID = '" & Trim(arrProcessParam(0)) & "' "
        '    dsProcess = CommonFxn.GetData(strQry)
        '    intValidSize = Val(dsProcess.Tables(0).Rows(0).Item("numVal1"))

        '    strQry = "select Consumption from dboperation" & Chr(254) & ".dbo.PackingLabelStd " & _
        '        " where StdID='0402' and ProductID='" & Trim(arrProcessParam(0)) & "' " & _
        '        " And ProductType='" & Trim(arrProcessParam(1)) & "' "
        '    If intValidSize = 1 Then
        '        strQry = strQry & " And ProductSize " & IIf(Trim(arrProcessParam(2)) = "", "is null", "='" & Trim(arrProcessParam(2)) & "'") & " "
        '    End If

        '    dsProcess = CommonFxn.GetData(strQry)
        '    dtHelp = dsProcess.Tables(0)
        '    If dtHelp.Rows.Count > 0 Then
        '        arrReturnValue(0) = dtHelp.Rows(0).Item("Consumption")
        '    Else
        '        arrReturnValue(0) = 0
        '    End If
        'End Sub
        'Private Sub ItemHelp()
        '    Dim strqry As String
        '    Dim i As Integer
        '    strqry = " select distinct itmmst.ItemNo as ItemCode, " & _
        '        " isnull(colmst.ColorDescr,'') as Color, " & _
        '        " isnull(sizemst.subDescr,'') as SizeDescr, " & _
        '        " isnull(unitmst.mainDescr,'') as Unit, " & _
        '        " itmmst.ColorID, itmmst.SizeID, itmmst.unitID, " & _
        '        " itmmst.UPCCode as UPC " & _
        '        " from Dboperation" & Chr(254) & ".dbo.itemmst itmmst " & _
        '        " Left join Dboperation" & Chr(254) & ".dbo.gddesign dmst on dmst.pGenRowID =itmmst.DesignID  " & _
        '        " Left join Dboperation" & Chr(254) & ".dbo.colormst colmst on colmst.pRowID =itmmst.ColorID  " & _
        '        " Left join Dboperation" & Chr(254) & ".dbo.gdsize sizemst on sizemst.pGenRowID =itmmst.SizeID  " & _
        '        " Left join Dboperation" & Chr(254) & ".dbo.gdTechnique Techmst on Techmst.pGenRowID =itmmst.TechID  " & _
        '        " Left join Dboperation" & Chr(254) & ".dbo.gdmodel modelmst on modelmst.pGenRowID =itmmst.ModelID  " & _
        '        " Left join sysmol.dbo.sysdata22 unitmst on unitmst.GenID='62' and  unitmst.mainID=itmmst.unitID  " & _
        '        " where itmmst.ItemNo ='" & arrProcessParam(0) & "'"
        '    dsProcess = CommonFxn.GetData(strqry)
        '    dtHelp = dsProcess.Tables(0)
        '    If arrReturnValue.Length < dtHelp.Columns.Count Then ReDim Preserve arrReturnValue(dtHelp.Columns.Count)
        '    For i = 0 To dtHelp.Columns.Count - 1
        '        arrReturnValue(i) = dtHelp.Rows(0).Item(i)
        '    Next
        'End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('COMMONHELP', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
