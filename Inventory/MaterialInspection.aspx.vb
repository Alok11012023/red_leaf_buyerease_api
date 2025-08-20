Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class MaterialInspection
        Inherits System.Web.UI.Page
        Public DicCapFxn As DictionaryCaption
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Dim ds As DataSet
        Public dtHdr, dtFabricDefectList, dtFabricDefectListCol, dtFormConfig As DataTable
        Public strOptionID, strTrxTypeID, strTrxTypeDs, strChallanDtlID, strStoreID, strQry, strAuditLog, strMaterialType, strValue, strValue2, strMatInspID, strStatus As String
        Public intDtFormat, intMode, intSuccess, intCloseMe, intExShowNoShow, intInspectionMode, blnSampleSizeCode, intMoreParamFormat As Integer
        Public blnMatInsp As Boolean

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

#Region " Load Form "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(MaterialInspection))

            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn, DicCapFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            'strStoreID = Trim(Request("StoreID"))
            strTrxTypeID = Trim(Request("TrxTypeID"))
            strChallanDtlID = Trim(Request("ChallanDtlID"))
            strMatInspID = Trim(Request("MatInspID"))

            If Trim(Request("hdChallanDtlID")) <> "" Then strChallanDtlID = Trim(Request("hdChallanDtlID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = 0 ' IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intInspectionMode = 1
            intMode = 1
            btnSubmit.Attributes.Add("onclick", "return callSubmit()")

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            DicCapFxn.LoadDictionaryCaption("51", False)
            Me.Title = "Material Inspection" & IIf(strMatInspID <> "", " No. - " & FrontObject.removeZeros(strMatInspID, 3) & "", "")

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("MATINSP")
            BuildClientSideScript()
        End Sub
#End Region


#Region " Load Data "
        Private Function LoadData() As Boolean

            ' == Load Material Inspection Header =================================================

            strQry = "     Select mMst.pRowID As MaterialID, Convert(int,0) as SrNo, cDtl.recType, ISNULL(cDtl.ItemID,'') As ItemID, ISNULL(mMst.ItemNo,'') As ItemNo, " & _
                " ISNULL(mMst.ItemNo,'') As ItemRef, ISNULL(mMst.ItemDescr,'') As ItemDescr, mMst.ItemTypeID, mMst.CategoryID, " & _
                " ISNULL(mMst.Numval1,0) As IsColor, ISNULL(mMst.Numval2,0) As IsSize, " & _
                " ISNULL(cDtl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
                " UnitID = (case when cDtl.UnitID is null then (case when mMst.PurchUnitid2 is null then ISNULL(mMst.PurchUnitID,'') else ISNULL(mMst.PurchUnitid2,'') End) else ISNULL(cDtl.UnitID,'') end),  " & _
                " UnitDs = (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End), " & _
                " MAX(cDtl.Rate) As Rate, MIN(cDtl.pRowID) As ChallanDtlRowID, ISNULL(MIN(cDtl.StockDt),cHdr.StockDt) As StockDt, MAX(cDtl.ExpiryDt) As ExpiryDt, " & _
                " SUM(cDtl.Qty) As Qty, SUM(cDtl.PhysicalQty) As PhysicalQty, SUM(cDtl.AcceptedQty) As AcceptedQty, SUM(cDtl.RejectedQty) As RejectedQty, SUM(cDtl.PhysicalStockQty) As PhysicalStockQty, SUM(cDtl.StockQty) As StockQty, " & _
                " 0 As recDirty, Isnull(cDtl.GSM,0) As GSM,ISNULL(mMst.Numval5,0) As IsGSMApplicable, " & _
                " ISNULL(mi.pRowID,'') As MatInspID, IsNULL(mi.DefectCheckList_InspectionResultID,'') As MaterialInspectionDefectList_InspectionResultID, " & _
                " ISNULL(mi.DefectCheckList_Remarks,'') As DefectCheckList_Remarks, ISNULL(mi.DefectCheckList_InspectionDt,getDate()) As DefectCheckList_InspectionDt, " & _
                " ISNULL(cHdr.StoreID,'') As StoreID, ISNULL(gdStore.MainDescr,'') As StoreName, " & _
                " ISNULL(cHdr.ToStoreID,'') As ToStoreID, ISNULL(gdStore2.MainDescr,'') As ToStoreName, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",mi.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",mi.recDt) recDt, ISNULL(um.UserName,'') As recUserName, cHdr.TrxType, " & _
                " ISNULL(cHdr.VendorID,'') As VendorID, ISNULL(gdVendor.DisplayName,'') As VendorName, cHdr.ChallanNo, ISNULL(mi.Status,'00') As Status " & _
                " From ChallanDtl cDtl " & _
                " Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID " & _
                " Inner Join GenMst gdStore on gdStore.pGenRowID = cHdr.StoreID " & _
                " Left Join Assoheader gdVendor on gdVendor.pRowID = cHdr.VendorID " & _
                " Left Join vwMaterialmst mMst on mMst.pRowid=cDtl.ItemID " & _
                " LEFT join SysData22 Sys On Sys.GenID = '03' And Sys.MainID = mMSt.ItemTypeID " & _
                " Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = cDtl.ColorID " & _
                " Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = cDtl.UnitID " & _
                " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = ISNULL(mMst.PurchUnitid2,mMst.PurchUnitID) " & _
                " Left Join GenMst gdStore2 on gdStore2.pGenRowID = cHdr.ToStoreID " & _
                " Left Join MaterialInspection mi On mi.ChallanDtlID = cDtl.pRowID " & _
                " Left Join UserMaster um On um.pUserID = mi.recUser " & _
                " Where cDtl.pRowID = '" & Trim(strChallanDtlID) & "' " & _
                " Group by cDtl.recType, ISNULL(cDtl.ItemID,''), ISNULL(mMst.ItemNo,''), ISNULL(mMst.ItemDescr,''), " & _
                " ISNULL(cDtl.ColorID,''), ISNULL(gdColor.MainDescr,''), cDtl.Remarks,ISNULL(mMst.Numval1,0),ISNULL(mMst.Numval2,0),ISNULL(mMst.Numval5,0), " & _
                " (case when cDtl.UnitID is null then (case when mMst.PurchUnitid2 is null then ISNULL(mMst.PurchUnitID,'') else ISNULL(mMst.PurchUnitid2,'') End) else ISNULL(cDtl.UnitID,'') end), " & _
                " (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End), Isnull(cDtl.GSM,0), ISNULL(mi.pRowID,''), " & _
                "  mMst.pRowID, mi.DefectCheckList_InspectionResultID, ISNULL(mi.DefectCheckList_Remarks,''), mMst.ItemTypeID, mMst.CategoryID, " & _
                " mi.DefectCheckList_InspectionDt, ISNULL(cHdr.StoreID,''), ISNULL(gdStore.MainDescr,''), ISNULL(cHdr.ToStoreID,''), ISNULL(gdStore2.MainDescr,''), " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",mi.recAddDt) , " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",mi.recDt) , ISNULL(um.UserName,'') , cHdr.TrxType, " & _
                " ISNULL(cHdr.VendorID,'') , ISNULL(gdVendor.DisplayName,''), cHdr.StockDt, cHdr.ChallanNo, ISNULL(mi.Status,'00') " & _
                " Order by ISNULL(cDtl.ItemID,''), ChallanDtlRowID, ISNULL(cDtl.ColorID,'') "

            ' ------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

            strMatInspID = Trim(dtHdr.Rows(0).Item("MatInspID"))
            strTrxTypeID = dtHdr.Rows(0).Item("TrxType")
            strStatus = Trim(dtHdr.Rows(0).Item("Status"))

            If Not IsPostBack Then
                FrontObject.FillSysData(cboStatus, "36")
                FrontObject.FindDropDown(cboStatus, dtHdr.Rows(0).Item("Status"))
            End If

            cboStatus.Visible = cboStatus.Items.Count > 1

            If Not IsDBNull(dtHdr.Rows(0).Item("recAddDt")) Then
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            ' =====================================================================================

            LoadDefectCheckLists()

            Return True
        End Function
#End Region


#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick

            GetMaterialInspectionDefectCheckList()

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' ------- Save Header ----------------------------------------------
            If Not SaveHdr() Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save Material Inspection Header Information!")
                Exit Sub
            End If
            ' ------------------------------------------------------------------


            ' ------- Save Material Inspection Defect Check List Information -----
            If Not SaveMaterialInspectionDefectList() Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save Material Inspection Information!")
                Exit Sub
            End If
            ' ------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            If intMode = 1 Then intSuccess = 1
            ErrorCode2Msg("")
            LoadData()
            FrontObject.FindDropDown(cboStatus, dtHdr.Rows(0).Item("Status"))
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal strErr As String = "")
            lblErrorMsg.Text = Trim(strErr)
            lblErrorMsg.Visible = Trim(strErr) <> ""
        End Sub

        Function GetHdr() As Boolean
            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MaterialInspectionDefectList_InspectionResultID", Trim(Request("hdMaterialInspectionDefectList_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DefectCheckList_Remarks", Trim(Request("txtMaterialInspectionDefectList_Remark")), False)
            FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DefectCheckList_InspectionDt", Request("hdMatInspDate"), False, "D")
            FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Status", Request("hdQRStatus"), False)
            ' -----------------------------------------------------------------
            Return True
        End Function
        Function SaveHdr() As Boolean

            GetHdr()

            Dim strNewID As String
            If Trim(strMatInspID) = "" Then
                strNewID = CommonFxn.GenerateNewID("MaterialInspection")
                strMatInspID = strNewID
                strQry = " Insert Into MaterialInspection (pRowID, LocID, ChallanDtlID, DefectCheckList_Remarks, DefectCheckList_InspectionResultID, " & _
                    " DefectCheckList_InspectionDt, Status, recUser, recAddUser, recDt, recAddDt )" & _
                    " Values (" & _
                    "'" & strNewID & "'," & _
                    "'" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                    "'" & strChallanDtlID & "'," & _
                    IIf(Trim(dtHdr.Rows(0).Item("DefectCheckList_Remarks")) = "", "NULL", "N'" & Replace(Trim(dtHdr.Rows(0).Item("DefectCheckList_Remarks")), "'", "''") & "'") & ", " & _
                    IIf(Trim(dtHdr.Rows(0).Item("MaterialInspectionDefectList_InspectionResultID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("MaterialInspectionDefectList_InspectionResultID")) & "'") & ", " & _
                    CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DefectCheckList_InspectionDt"))) & ", " & _
                    "'" & Trim(dtHdr.Rows(0).Item("Status")) & "'," & _
                    "'" & CommonFxn.User.ID & "', " & _
                    "'" & CommonFxn.User.ID & "', " & _
                    "getDate(), getDate() " & _
                    ")"
            Else
                strQry = " Update MaterialInspection Set " & _
                    " DefectCheckList_Remarks = " & IIf(Trim(dtHdr.Rows(0).Item("DefectCheckList_Remarks")) = "", "NULL", "N'" & Replace(Trim(dtHdr.Rows(0).Item("DefectCheckList_Remarks")), "'", "''") & "'") & ", " & _
                    " DefectCheckList_InspectionDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DefectCheckList_InspectionDt"))) & ", " & _
                    " DefectCheckList_InspectionResultID = " & IIf(Trim(dtHdr.Rows(0).Item("MaterialInspectionDefectList_InspectionResultID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("MaterialInspectionDefectList_InspectionResultID")) & "'") & ", " & _
                    " Status = '" & Trim(dtHdr.Rows(0).Item("Status")) & "'," & _
                    " recDt = getDate(), " & _
                    " recUser = '" & CommonFxn.User.ID & "'" & _
                    " Where pRowID = '" & strMatInspID & "'"
            End If

            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Return True
        End Function

#End Region

#Region " Fabric Inspection - Defect CheckLists "
        Private Sub LoadDefectCheckLists()
            Dim sSql As String

            '----- Build Query ------------------------------------------------
            sSql = " SELECT CatM.CategoryID, ISNULL(CatM.MoreLevel1,'') As Level1, ISNULL(CatM.MoreLevel2,'') As Level2, ISNULL(CatM.MoreLevel3,'') As Level3, " & _
                " ISNULL(CatM.MoreLevel4,'') As Level4, ISNULL(CatM.MoreLevel5,'') As Level5, ISNULL(CatM.MoreLevel6,'') As Level6, ISNULL(CatM.MoreLevel7,'') As Level7, " & _
                " ISNULL(CatM.MoreLevel8,'') As Level8, ISNULL(CatM.MoreLevel9,'') As Level9, ISNULL(CatM.MoreLevel10,'') As Level10, " & _
                " ISNULL(CatM.FieldType,'') As FieldType, ISNULL(CatM.ShowTotal,'') As ShowTotal " & _
                " FROM CategoryMst CatM " & _
                " INNER JOIN MaterialMst MM ON MM.CategoryID = CatM.CategoryID " & _
                " WHERE MM.pRowID = '" & Trim(dtHdr.Rows(0).Item("MaterialID")) & "' "

            sSql &= "        " & Chr(253) & "      " & _
                " SELECT dchl.pRowID, ISNULL(Colour, '') As Colour, ISNULL(Weight, 0) As Weight, ISNULL(DyePatches, '') As DyePatches, " & _
                " ISNULL(Streaks, '') As Streaks, ISNULL(NeedleHoles, '') As NeedleHoles, ISNULL(KnittingHoles, '') As KnittingHoles, " & _
                " ISNULL(ShutoffTear, '') As ShutoffTear, ISNULL(SinkerLine, '') As SinkerLine, ISNULL(DeadCotton, '') As DeadCotton, " & _
                " ISNULL(FabricTwistMarks, '') As FabricTwistMarks, ISNULL(Contaminations, '') As Contaminations, ISNULL(Others, '') As Others, ISNULL(Result, '') As Result, " & _
                " ISNULL(chrVal01, '') AS chrVal01, ISNULL(chrVal02, '') AS chrVal02, ISNULL(chrVal03, '') AS chrVal03, ISNULL(chrVal04, '') AS chrVal04, " & _
                " ISNULL(chrVal05, '') AS chrVal05, ISNULL(chrVal06, '') AS chrVal06, ISNULL(chrVal07, '') AS chrVal07, ISNULL(chrVal08, '') AS chrVal08, " & _
                " ISNULL(chrVal09, '') AS chrVal09, ISNULL(chrVal10, '') AS chrVal10,  1 As IsSelected, 0 As recDirty " & _
                " FROM MaterialInspection_DefectCheckLists dchl " & _
                " Inner Join MaterialInspection MInsp On MInsp.pRowID = dchl.MatInspID " & _
                " WHERE MInsp.ChallanDtlID = '" & Trim(strChallanDtlID) & "' "
            '------------------------------------------------------------------

            ds = CommonFxn.GetData(sSql)
            If IsNothing(ds) OrElse ds.Tables.Count < 2 Then Return
            dtFabricDefectListCol = ds.Tables(0)
            dtFabricDefectList = ds.Tables(1)
        End Sub

        Public Sub DisplayMatrialInspection_CheckList()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "MatInsp_DefectCheckLists")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrMatInsp_DefectCheckLists' id='exHdrMatInsp_DefectCheckLists' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "MatInsp_DefectCheckLists" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgMatInsp_DefectCheckLists' id='exImgMatInsp_DefectCheckLists' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblMatInsp_DefectCheckLists' name='anctblMatInsp_DefectCheckLists' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "MatInsp_DefectCheckLists" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~826"))
            If dtFabricDefectList.Rows.Count > 0 Then
                Response.Write("&nbsp;[" & Format(dtFabricDefectList.Rows.Count, "##,##0") & "]")
            Else : Response.Write("<span class='ErrorMessage'>&nbsp;None</span>")
            End If
            Response.Write("</a>&nbsp;")

            Response.Write("</td>")

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exMatInsp_DefectCheckLists' name='exMatInsp_DefectCheckLists' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            Response.Write("<td width='2%' colspan='2' nowrap id='exMatInsp_DefectCheckLists' name='exMatInsp_DefectCheckLists' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("MaterialInspectionDefectList_InspectionResultID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ---------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Defect Table Details =============================================
            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                   & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_InspectionReportEntry_DefectList_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"
            Response.Write("<tr id = 'exMatInsp_DefectCheckLists' name = 'exMatInsp_DefectCheckLists' onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' >")
            Response.Write("<td colspan='15' width='100%' valign='top' class='BorderLeftSilver BorderRightSilver'>")

            ' ----- Added a table for creating GSM Column For Showing Fabric Inspection ------------
            Response.Write("<table id='Defects' name='Defects' width='100%' cellspacing='0' cellpadding='2' border='0' borderColor='silver'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' width='34.85%' bgcolor='#e2e2e2' id='DefectsDetail1' name='DefectsDetail1' valign='middle' class='BorderLeftSilver BorderTopSilver BorderRightSilver questext2 Bold'>&nbsp;&nbsp;</td>")
            Response.Write("<td nowrap align='center' width='57.2%' bgcolor='#e2e2e2' id='DefectsDetail2' name='DefectsDetail2' valign='middle' class='BorderTopSilver questext2 Bold'>&nbsp;Defects Found&nbsp;</td>")
            Response.Write("<td nowrap align='center' bgcolor='#e2e2e2' id='DefectsDetail3' name='DefectsDetail3' valign='middle' class='BorderLeftSilver BorderTopSilver BorderRightSilver questext2 Bold'>&nbsp;&nbsp;</td>")
            Response.Write("</table>")
            ' --------------------------------------------------------------------------------------

            Response.Write("<table id='MaterialInspectionDefectList_Table' name='MaterialInspectionDefectList_Table' width='100%' cellspacing='0' cellpadding='2' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Fabric Inspection Table ==============================================

            Response.Write("<tr>")

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exMatInsp_DefectCheckLists' name = 'exMatInsp_DefectCheckLists' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exMatInsp_DefectCheckLists' name = 'exMatInsp_DefectCheckLists' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtMaterialInspectionDefectList_Remark' name='txtMaterialInspectionDefectList_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtHdr.Rows(0).Item("DefectCheckList_Remarks")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td colspan='15' nowrap align='left' class='BorderTopSilver'>&nbsp;")
            Response.Write("<input type='hidden' id='hdMatInsp_DefectCheckLists' name='hdMatInsp_DefectCheckLists' value='7' />")
            Response.Write("<input type='hidden' id='hdMatInsp_FabricInspectionDefectList_Save' name='hdMatInsp_FabricInspectionDefectList_Save' value='' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("</table>")

        End Sub

        Private Function BuildJScript_MaterialInspectionDefectList() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder
            Dim sVal, sVal1, sFieldType As String
            Dim intLoop, iCol As Integer

            Page.ClientScript.RegisterClientScriptInclude("MaterialInspectionDefectList_JS", "Scripts/MaterialInspectionDefectList.js")
            ' If Not blnFabricInspection OrElse IsNothing(dtFabricDefectListCol) OrElse IsNothing(dtFabricDefectList) OrElse dtFabricDefectListCol.Rows.Count < 1 OrElse Trim(dtFabricDefectListCol.Rows(0).Item("FieldType")) = "" Then Return scScript

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append(" FillComboFromArray('cboMaterialInspectionDefectList_InspectionResultID', InspectionResultArray, 'hdMaterialInspectionDefectList_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Set Var -------------------------------------------------
            sVal = "" : sFieldType = ""
            sVal1 = UCase(Trim(dtFabricDefectListCol.Rows(0).Item("FieldType")))

            For intLoop = 1 To 3
                If Trim(dtFabricDefectListCol.Rows(0).Item("Level" & intLoop)) <> "" Then
                    sVal &= "|&nbsp;" & Trim(dtFabricDefectListCol.Rows(0).Item("Level" & intLoop)) & "&nbsp;"
                    sFieldType &= IIf(Trim(sFieldType) <> "", "|", "") & IIf(Mid(sVal1, intLoop, 1) = "N", 1, 0)
                Else
                    sFieldType &= IIf(Trim(sFieldType) <> "", "|", "") & "-1"
                End If
            Next

            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~271"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~272"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~273"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~01"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~274"))

            '-------------- Added Caption For Creating columns in Fabric Inspection Report -------------------------------
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~811"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~812"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~813"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~814"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~815"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~816"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~817"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~818"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~819"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~820"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~821"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~822"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~823"))
            '--------------------------------------------------------------------------------------------------------------

            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~282") & vbNewLine)

            scScript.Append(" MaterialInspectionDefectList_setVars(" & intInspectionMode & ", " & CommonFxn.User.ScreenType & ", " & _
                  " " & Chr(34) & FrontObject.FixJSText(sVal) & Chr(34) & ",  " & Chr(34) & sFieldType & Chr(34) & ", " & Chr(34) & Trim(dtFabricDefectListCol.Rows(0).Item("ShowTotal")) & Chr(34) & " );" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------
            If dtFabricDefectList.Rows.Count > 0 Then
                For intLoop = 0 To dtFabricDefectList.Rows.Count - 1
                    sVal = ""
                    For iCol = 1 To 10
                        sVal &= IIf(Trim(sVal) <> "", "|", "") & Trim(dtFabricDefectList.Rows(intLoop).Item("chrVal" & Format(iCol, "00")))
                    Next

                    scScript.Append("MaterialInspectionDefectList_addItem('" & Trim(dtFabricDefectList.Rows(intLoop).Item("pRowID")) & "', " & _
                        "'" & Replace(Replace(Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Colour")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") & "', " & _
                        "" & Val(dtFabricDefectList.Rows(intLoop).Item("Weight")) & ", " & _
                        " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("DyePatches")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Streaks")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("NeedleHoles")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("KnittingHoles")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("ShutOffTear")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("SinkerLine")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("DeadCotton")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("FabricTwistMarks")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Contaminations")), "'", "&#39;") & "', " & _
                        "'" & Replace(Replace(Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Others")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") & "', " & _
                        "'" & Replace(Replace(Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Result")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") & "', " & _
                        "" & Val(dtFabricDefectList.Rows(intLoop).Item("IsSelected")) & ", " & _
                        "'" & Replace(Replace(Replace(Trim(sVal), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") & "');" & vbNewLine)
                Next
            Else
                scScript.Append("jsFabricInspectionDefectListAdd(2);" & vbNewLine)
            End If
            scScript.Append("MaterialInspectionDefectList_Footer();" & vbNewLine)
            scScript.Append("setTimeout('jsCalcTotalCountForFabInspDefectListAll()', 1000);" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ---------- Set Index --------------------------------------------------
            scScript.Append("MaterialInspectionDefectList_SetIndex(MaterialInspectionDefectList_Heading_Rows);" & vbNewLine)
            ' ------------------------------------------------------------------------
            Return scScript
        End Function

        Private Sub GetMaterialInspectionDefectCheckList()

            Dim ndrDetails, drDetails() As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount, iCol As Integer

            ' ------- GET Product Specification -------------------------------
            If Trim(Request("hdMatInsp_FabricInspectionDefectList_Save")) = "" Then Exit Sub
            arrRowDetail = Split(Request("hdMatInsp_FabricInspectionDefectList_Save"), "|~!")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "!~|")
                If arrDetails.Length < 15 Then ReDim Preserve arrDetails(14)
                drDetails = dtFabricDefectList.Select("pRowID = '" & Trim(arrDetails(0)) & "'")

                If drDetails.Length < 1 Then
                    ndrDetails = dtFabricDefectList.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("Colour") = Trim(arrDetails(1))
                    ndrDetails("Weight") = Val(arrDetails(2))
                    ndrDetails("DyePatches") = Trim(arrDetails(3))
                    ndrDetails("Streaks") = Trim(arrDetails(4))
                    ndrDetails("NeedleHoles") = Trim(arrDetails(5))
                    ndrDetails("KnittingHoles") = Trim(arrDetails(6))
                    ndrDetails("ShutOffTear") = Trim(arrDetails(7))
                    ndrDetails("SinkerLine") = Trim(arrDetails(8))
                    ndrDetails("DeadCotton") = Trim(arrDetails(9))
                    ndrDetails("FabricTwistMarks") = Trim(arrDetails(10))
                    ndrDetails("Contaminations") = Trim(arrDetails(11))
                    ndrDetails("Others") = Trim(arrDetails(12))
                    ndrDetails("Result") = Trim(arrDetails(13))
                    ndrDetails("IsSelected") = Val(arrDetails(14))
                    For iCol = 1 To 10
                        ndrDetails("chrVal" & Format(iCol, "00")) = Trim(arrDetails(14 + iCol))
                    Next
                    ndrDetails("recDirty") = 1

                    dtFabricDefectList.Rows.Add(ndrDetails)
                Else
                    If Trim(drDetails(0).Item("Colour")) <> Trim(arrDetails(1)) _
                            OrElse Val(drDetails(0).Item("Weight")) <> Val(arrDetails(2)) _
                            OrElse Trim(drDetails(0).Item("DyePatches")) <> Trim(arrDetails(3)) _
                            OrElse Trim(drDetails(0).Item("Streaks")) <> Trim(arrDetails(4)) _
                            OrElse Trim(drDetails(0).Item("NeedleHoles")) <> Trim(arrDetails(5)) _
                            OrElse Trim(drDetails(0).Item("KnittingHoles")) <> Trim(arrDetails(6)) _
                            OrElse Trim(drDetails(0).Item("ShutOffTear")) <> Trim(arrDetails(7)) _
                            OrElse Trim(drDetails(0).Item("SinkerLine")) <> Trim(arrDetails(8)) _
                            OrElse Trim(drDetails(0).Item("DeadCotton")) <> Trim(arrDetails(9)) _
                            OrElse Trim(drDetails(0).Item("FabricTwistMarks")) <> Trim(arrDetails(10)) _
                            OrElse Trim(drDetails(0).Item("Contaminations")) <> Trim(arrDetails(11)) _
                            OrElse Trim(drDetails(0).Item("Others")) <> Trim(arrDetails(12)) _
                            OrElse Trim(drDetails(0).Item("Result")) <> Trim(arrDetails(13)) _
                            OrElse Val(drDetails(0).Item("IsSelected")) <> Val(arrDetails(14)) Then
                        drDetails(0)("Colour") = Trim(arrDetails(1))
                        drDetails(0)("Weight") = Val(arrDetails(2))
                        drDetails(0)("DyePatches") = Trim(arrDetails(3))
                        drDetails(0)("Streaks") = Trim(arrDetails(4))
                        drDetails(0)("NeedleHoles") = Trim(arrDetails(5))
                        drDetails(0)("KnittingHoles") = Trim(arrDetails(6))
                        drDetails(0)("ShutOffTear") = Trim(arrDetails(7))
                        drDetails(0)("SinkerLine") = Trim(arrDetails(8))
                        drDetails(0)("DeadCotton") = Trim(arrDetails(9))
                        drDetails(0)("FabricTwistMarks") = Trim(arrDetails(10))
                        drDetails(0)("Contaminations") = Trim(arrDetails(11))
                        drDetails(0)("Others") = Trim(arrDetails(12))
                        drDetails(0)("Result") = Trim(arrDetails(13))
                        drDetails(0)("IsSelected") = Val(arrDetails(14))
                        drDetails(0)("recDirty") = 1
                    End If
                    For iCol = 1 To 10
                        If Trim(drDetails(0).Item("chrVal" & Format(iCol, "00"))) <> Trim(arrDetails(14 + iCol)) Then
                            drDetails(0)("chrVal" & Format(iCol, "00")) = Trim(arrDetails(14 + iCol))
                            drDetails(0)("recDirty") = 1
                        End If
                    Next
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveMaterialInspectionDefectList() As Boolean

            Dim strNewID As String
            Dim iCol As Integer

            ' ------- Save Material Inspection Details -----------------------------
            strNewID = ""
            For intLoop = 0 To dtFabricDefectList.Rows.Count - 1
                If Val(dtFabricDefectList.Rows(intLoop).Item("recDirty")) < 1 Then Continue For
                strNewID = Trim(dtFabricDefectList.Rows(intLoop).Item("pRowID"))
                If strNewID = "" Then
                    If Val(dtFabricDefectList.Rows(intLoop).Item("IsSelected")) > 0 Then       ' Insert
                        strNewID = CommonFxn.GenerateNewID("MaterialInspection_DefectCheckLists")
                        strQry = "INSERT INTO MaterialInspection_DefectCheckLists " & _
                            " (pRowId, LocID, MatInspID, Colour, Weight, DyePatches, Streaks, NeedleHoles, KnittingHoles, " & _
                            " ShutOffTear, SinkerLine, DeadCotton, FabricTwistMarks, Contaminations, Others, Result " & _
                            " , chrVal01, chrVal02, chrVal03, chrVal04, chrVal05, chrVal06, chrVal07, chrVal08, chrVal09, chrVal10, " & _
                            " recAddDt, recDt, recEnable, recDirty, recAddUser, recUser) " & _
                            " Values ('" & Trim(strNewID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strMatInspID & "'," & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Colour")), "'", "''") & "', " & _
                            " " & Val(dtFabricDefectList.Rows(intLoop).Item("Weight")) & ", " & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("DyePatches")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Streaks")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("NeedleHoles")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("KnittingHoles")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("ShutOffTear")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("SinkerLine")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("DeadCotton")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("FabricTwistMarks")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Contaminations")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Others")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Result")), "'", "''") & "', "
                        For iCol = 1 To 10
                            strQry &= " N'" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("chrVal" & Format(iCol, "00"))), "'", "''") & "', "
                        Next
                        strQry &= " getdate(), getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    If Val(dtFabricDefectList.Rows(intLoop).Item("IsSelected")) > 0 Then       ' Update
                        strQry = "UPDATE MaterialInspection_DefectCheckLists SET " & _
                            " Colour = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Colour")), "'", "''") & "', " & _
                            " Weight = " & Val(dtFabricDefectList.Rows(intLoop).Item("Weight")) & ", " & _
                            " DyePatches = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("DyePatches")), "'", "''") & "', " & _
                            " Streaks = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Streaks")), "'", "''") & "', " & _
                            " NeedleHoles = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("NeedleHoles")), "'", "''") & "', " & _
                            " KnittingHoles = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("KnittingHoles")), "'", "''") & "', " & _
                            " ShutOffTear = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("ShutOffTear")), "'", "''") & "', " & _
                            " SinkerLine = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("SinkerLine")), "'", "''") & "', " & _
                            " DeadCotton = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("DeadCotton")), "'", "''") & "', " & _
                            " FabricTwistMarks = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("FabricTwistMarks")), "'", "''") & "', " & _
                            " Contaminations = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Contaminations")), "'", "''") & "', " & _
                            " Others = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Others")), "'", "''") & "', " & _
                            " Result = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("Result")), "'", "''") & "', "
                        For iCol = 1 To 10
                            strQry &= " chrVal" & Format(iCol, "00") & " = '" & Replace(Trim(dtFabricDefectList.Rows(intLoop).Item("chrVal" & Format(iCol, "00"))), "'", "''") & "', "
                        Next
                        strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & dtFabricDefectList.Rows(intLoop).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else                                                                ' Delete
                        strQry = " DELETE MaterialInspection_DefectCheckLists Where pRowID = '" & dtFabricDefectList.Rows(intLoop).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            ' --------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Common Functions"
        Private Sub DisplayHTMLCombo(ByVal sObject As String, Optional ByVal sWidth As String = "100%", Optional ByVal sOnChange As String = "", Optional ByVal strFeedObjName As String = "")
            Dim strStyle As String
            If Trim(sOnChange) = "" Then
                sOnChange = "SetComboBoxByID(" & Chr(34) & "cbo" & sObject & "" & Chr(34) & "," & Chr(34) & "hd" & sObject & "" & Chr(34) & "," & Chr(34) & Chr(34) & ")"
            End If
            Response.Write("<input type='hidden' name='hd" & sObject & "' id='hd" & sObject & "' value='" & Trim(dtHdr.Rows(0).Item(sObject)) & "' />")
            Response.Write("&nbsp;<select id='cbo" & sObject & "' name='cbo" & sObject & "' " _
                & " " & IIf(intMode > 0, " onchange='" & sOnChange & "'  ", " disabled ") & " " _
                & " class='InputBorder questext2' style='width:" & sWidth & ";'></select>&nbsp;")

            strStyle = "display:none;"
            If blnSampleSizeCode AndAlso Trim(strFeedObjName) <> "" AndAlso Trim(dtHdr.Rows(0).Item(sObject)) = "" AndAlso Val(dtHdr.Rows(0).Item(strFeedObjName)) > 0 Then strStyle = ""
            DisplayHTMLText(strFeedObjName, 10, "40px", 0, , , strStyle)

        End Sub

        Private Sub DisplayHTMLText(ByVal sObject As String, ByVal iMax As Integer, Optional ByVal sWidth As String = "100%", Optional ByVal iPrecision As Integer = -1, Optional ByVal bReadOnly As Boolean = False, Optional ByVal sOnChange As String = "", Optional ByVal sStyle As String = "")
            Dim sValue, sBlur As String

            If iPrecision >= 0 Then
                sBlur = "onblur='" & IIf(iPrecision > 0, "checkNumeric(this,0)", "checkInteger(this,0)") & "' "
                sValue = "0" & IIf(iPrecision > 0, "." & Replace(Space(iPrecision), " ", "#"), "")
                If Trim(sObject) = "" OrElse IsDBNull(dtHdr.Rows(0).Item(sObject)) Then
                    sValue = "NA"
                Else : sValue = Format(Val(dtHdr.Rows(0).Item(sObject)), sValue)
                End If
            Else
                sBlur = ""
                If Trim(sObject) = "" OrElse IsDBNull(dtHdr.Rows(0).Item(sObject)) Then
                    sValue = "NA"
                Else : sValue = Replace(Trim(dtHdr.Rows(0).Item(sObject)), "'", "&#39;")
                End If
            End If
            If Trim(sOnChange) = "" Then sOnChange = sBlur
            sStyle &= ";width:" & sWidth & "" : If iPrecision >= 0 Then sStyle &= ";Text-Align:right"
            Response.Write("<input type='text' id='txt" & sObject & "' name='txt" & sObject & "' maxlength='" & iMax & "' " _
                & " value='" & sValue & "' " & IIf(intMode > 0 And Not bReadOnly, " " & sOnChange & " ", " readOnly ") & " " _
                & " class='" & IIf(intMode > 0 And Not bReadOnly, " InputBorder ", " InputNoBorder ") & " questext2' " _
                & " style='" & sStyle & "' />")
        End Sub

#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.StockTranxEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('MATERIALINSPECTION', MaterialInspection, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ---------------------------------------------------------------------- 

            ' ----- Load Combo Arrays -----------------------------------------
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("530", "", "", "", "pGenRowID"), "InspectionResult"))


            sbScript.Append("//====== Page Load =======================================================" & vbNewLine & vbNewLine)
            sbScript.Append(" function pload() {" & vbNewLine)
            If intSuccess = 1 Then
                'sbScript.Append("   SetParentValueByID('hdItemIDNot2Save', '', '" & dtHdr.Rows(0).Item("ItemID") & "');" & vbNewLine)
                sbScript.Append("   SetParentAttributeByID('btnUpdate', '', 'click', '');" & vbNewLine)
            End If
            If intCloseMe = 1 Then
                sbScript.Append("   CloseME();" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)


            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ------------------- Call Submit ---------------------------------
            sbScript.Append(" function callSubmit(){ " & vbNewLine)
            sbScript.Append("   SetValueByID('hdQRStatus','',GetValueByID('cboStatus','vcbo'));" & vbNewLine)
            sbScript.Append("   if(!MaterialInspectionDefectList_Save())" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   return true; " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' ----------------------------------------------------------------------

            sbScript.Append(BuildJScript_MaterialInspectionDefectList())

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
