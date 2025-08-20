Namespace BuyerEaseBH

    Partial Class SREDIEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public EDIFxn As EDIImport
        Public POFxn As POClass

        Public DataSet, Dstemp As DataSet
        Public dtEDIHdr, dtEDIDtl, dtSRHdr As DataTable

        Public strOptionID, strpRowID, strSRCaption, strAuditLog, strQry As String
        Public intDtFormat, intMode, intCloseMe, intRefresh As Integer
        Public blnProcess, blnProcessTeam, blnMap, blnLinkAnyPO, blnCanProcess As Boolean
        Public IsColor, IsImages, IsComments As Boolean
        Dim ProcessOn As Boolean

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
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(SREDIEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            EDIFxn = New EDIImport(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strSRCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()
            Me.Title = "EDI Customer" & strSRCaption
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            Dim strValue, strValue2 As String
            Dim intStep As Int16

            strValue = ""
            ' If intMode > 0 Then strValue = "Save & "
            ' -------------------------------------------------------------------------

            ' ----- Next Button -------------------------------------------------------
            If wzSRMapping.ActiveStepIndex < wzSRMapping.WizardSteps.Count - 1 Then
                intStep = GetStepIndex(wzSRMapping.ActiveStepIndex, 1)
                strValue2 = Trim(wzSRMapping.WizardSteps(intStep).Title)
                If wzSRMapping.ActiveStepIndex = 0 Then
                    wzSRMapping.StartNextButtonText = strValue & "NEXT (" & strValue2 & ") >>"
                ElseIf intStep = wzSRMapping.WizardSteps.Count - 1 Then
                    wzSRMapping.StepNextButtonText = strValue & "FINISH >>"
                Else    ' If wzSRMapping.ActiveStepIndex < wzSRMapping.WizardSteps.Count - 1 Then
                    wzSRMapping.StepNextButtonText = strValue & "NEXT (" & strValue2 & ") >>"
                End If
            End If
            ' -------------------------------------------------------------------------

            ' ----- Previous Button ---------------------------------------------------
            If wzSRMapping.ActiveStepIndex > 0 Then
                intStep = GetStepIndex(wzSRMapping.ActiveStepIndex, -1)
                strValue2 = Trim(wzSRMapping.WizardSteps(intStep).Title)
                If wzSRMapping.ActiveStepIndex = wzSRMapping.WizardSteps.Count - 1 Then
                    wzSRMapping.FinishPreviousButtonText = "<< BACK (" & strValue2 & ")"
                Else        ' If wzSRMapping.ActiveStepIndex > 0 Then
                    wzSRMapping.StepPreviousButtonText = "<< BACK (" & strValue2 & ")"
                End If
            End If
            ' -------------------------------------------------------------------------

            ' ----- Finish Button -----------------------------------------------------
            If intMode > 0 And wzSRMapping.ActiveStepIndex = wzSRMapping.WizardSteps.Count - 1 And dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("Status") > 0 And Trim(lblErrorMsg.Text) = "" Then ErrorCode2Msg("Mark the " & strSRCaption & " as OPEN before it can be Updated!")
            End If

            '' blnCanProcess = True
            If blnCanProcess Then
                wzSRMapping.FinishCompleteButtonText = IIf(Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "", "Insert", "Update") & " " & strSRCaption
                wzSRMapping.FinishCompleteButtonStyle.Width = wzSRMapping.StepPreviousButtonStyle.Width
            Else
                wzSRMapping.FinishCompleteButtonText = ""
                wzSRMapping.FinishCompleteButtonStyle.Width = 0
            End If
            ' wzSRMapping.FinishCompleteButtonStyle.Width = DirectCast(IIf(blnCanProcess, 50, 0), Object)
            ' -------------------------------------------------------------------------

            ' ----- Header text -------------------------------------------------------
            wzSRMapping.HeaderText = "&nbsp;" & Trim(wzSRMapping.WizardSteps(wzSRMapping.ActiveStepIndex).Title) & " Details&nbsp;"
            wsColors.Title = IIf(IsColor, "Colors", "<span style=display:none>Colors</span>")
            wsImages.Title = IIf(IsImages, "Pictures", "<span style=display:none>Pictures</span>")
            wsComments.Title = IIf(IsComments, "Comments", "<span style=display:none>Comments</span>")
            ' -------------------------------------------------------------------------
            BuildClientSideScript()

        End Sub

#Region " Wizard Navigation "
        Protected Sub wzSRMapping_ActiveStepChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles wzSRMapping.ActiveStepChanged
            If ProcessOn Then Exit Sub
            ProcessOn = True
            If dtEDIHdr.Rows(0).Item("MapOkayUpto") < 2 And wzSRMapping.ActiveStepIndex > dtEDIHdr.Rows(0).Item("MapOkayUpto") Then
                wzSRMapping.ActiveStepIndex = dtEDIHdr.Rows(0).Item("MapOkayUpto") + 1
            End If
            ProcessOn = False

        End Sub
        Protected Sub wzSRMapping_PreviousButtonClick(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.WizardNavigationEventArgs) Handles wzSRMapping.PreviousButtonClick
            If Not SaveEDIDetails(e.CurrentStepIndex) Then
                e.Cancel = True
                Exit Sub
            End If

            wzSRMapping.ActiveStepIndex = GetStepIndex(e.CurrentStepIndex, -1)
        End Sub
        Protected Sub wzSRMapping_NextButtonClick(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.WizardNavigationEventArgs) Handles wzSRMapping.NextButtonClick
            If Not SaveEDIDetails(e.CurrentStepIndex) Then
                e.Cancel = True
                Exit Sub
            End If

            wzSRMapping.ActiveStepIndex = GetStepIndex(e.CurrentStepIndex, 1)
        End Sub
        Protected Sub wzSRMapping_SideBarButtonClick(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.WizardNavigationEventArgs) Handles wzSRMapping.SideBarButtonClick
            If Not SaveEDIDetails(e.CurrentStepIndex) Then
                e.Cancel = True
                Exit Sub
            End If
            wzSRMapping.ActiveStepIndex = e.NextStepIndex
        End Sub
        Private Function GetStepIndex(ByVal intCurrentStep As Int16, ByVal intDirection As Int16) As Int16

            If intDirection < 0 Then
                intCurrentStep -= 1
                While intCurrentStep > 0
                    If (Not IsColor And wzSRMapping.WizardSteps(intCurrentStep).ID = wsColors.ID) _
                        Or (Not IsImages And wzSRMapping.WizardSteps(intCurrentStep).ID = wsImages.ID) _
                        Or (Not IsComments And wzSRMapping.WizardSteps(intCurrentStep).ID = wsComments.ID) Then
                        intCurrentStep -= 1
                    Else : Exit While
                    End If
                End While
            Else
                intCurrentStep += 1
                While intCurrentStep < wzSRMapping.WizardSteps.Count - 1
                    If (Not IsColor And wzSRMapping.WizardSteps(intCurrentStep).ID = wsColors.ID) _
                        Or (Not IsImages And wzSRMapping.WizardSteps(intCurrentStep).ID = wsImages.ID) _
                        Or (Not IsComments And wzSRMapping.WizardSteps(intCurrentStep).ID = wsComments.ID) Then
                        intCurrentStep += 1
                    Else : Exit While
                    End If
                End While
            End If
            Return intCurrentStep
        End Function
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean

            ' ======== Load Header ==========================================================================
            strQry = " Select d0.pRowID, d0.EDIFileID, d0.IsMapped, d0.IsMapped0, d0.IsMapped1, d0.MappingString, d0.MapOkayUpto, " & _
                " " & _
                " ISNULL(d0.CustomerID,'') As CustomerID, d0.ClientName As CustomerName, ISNULL(cust.DisplayName,'') as MasterCustomerName, " & _
                " ISNULL(d0.VendorID,'') As VendorID, d0.VendorName, ISNULL(vend.DisplayName,'') as MasterVendorName, " & _
                " ISNULL(d0.HasDepartment,-1) As HasDepartment, ISNULL(d0.DeptID,'') As DeptID, ISNULL(gdDept.MainDescr,'') as DeptName, " & _
                " " & _
                " ISNULL(d0.SRItemID,'') As SRItemID, d0.ClientItemCode, d0.MasterClientItemCode, " & _
                " d0.VendorItemCode, d0.MasterVendorItemCode, d0.HTS, d0.MasterHTS, " & _
                " ISNULL(ItemMst.ItemNo,'') As ItemNo, Convert(varchar(100),'') As ItemRef, d0.Description as ItemDescr, " & _
                " ISNULL(ItemMst.ItemDescr,'') As MasterItemDescr, ISNULL(gdProd.numVal2,0) As IsColor, " & _
                " ISNULL(d0.HasColors,-1) As HasColors, ISNULL(d0.SampleRequestID,'') As SampleRequestID, d0.SRStatus, " & _
                " ISNULL(d0.MOQUnitsID, '') as MOQUnitsID, d0.MOQUnits, " & _
                " " & _
                " ISNULL(d0.BaseMaterialID, '') as BaseMaterialID, d0.MaterialComposition as BaseMaterialName, ISNULL(mm.ItemDescr,'') as MasterBaseMaterialName, " & _
                " ISNULL(d0.CompositionID, '') as CompositionID, d0.Composition as CompositionName, " & _
                " " & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) < 1, "ISNULL(gdCompos.MainDescr,'')", "d0.MasterComposition") & " As MasterCompositionName, " & _
                " " & _
                " ISNULL(d0.TeamID, '') as TeamID, ISNULL(Team.TeamDescr,'') as TeamName, " & _
                " ISNULL(d0.MRID, '') as MRID, ISNULL(stMR.UserName,'') as MRName, " & _
                " ISNULL(d0.SeasonID, '') as SeasonID, d0.Program as SeasonName, ISNULL(gdSeason.MainDescr,d0.Program) as MasterSeasonName, " & _
                " ISNULL(d0.BuyerID,'') As BuyerID, ISNULL(d0.QRID, '') as QRID, ISNULL(d0.LRID, '') as LRID, ISNULL(d0.QPAID, '') as QPAID, " & _
                " " & _
                " d0.Price, d0.MasterPrice, d0.MOQ, d0.MasterMOQ, " & _
                " ISNULL(d0.CurrencyID,'') As CurrencyID, d0.CurrencyName, " & _
                " ISNULL(d0.FOBPtID,'') As PriceTermID, d0.FOBPoint As PriceTermName, "

            ' ---- Logistic -----------------------------------------------------------
            strQry &= " ISNULL(d0.MeasurementUnitID,-1) As MeasurementUnitID, d0.MeasurementUnit, " & _
                " ISNULL(d0.WeightUnitID,-1) As WeightUnitID, d0.WeightUnit, " & _
                " ISNULL(d0.VolumeUnitID,-1) As VolumeUnitID, d0.VolumeUnit, " & _
                " " & _
                " d0.ProductPackDescription, d0.MasterProductPackDescription, d0.ProductLength, d0.MasterProductLength, " & _
                " d0.ProductWidth, d0.MasterProductWidth, d0.ProductHeight, d0.MasterProductHeight, " & _
                " d0.ProductBarCodeType, d0.MasterProductBarCodeType, d0.ProductBarCode, d0.MasterProductBarCode, " & _
                " d0.ProductWeight, d0.MasterProductWeight, d0.ProductVolume, d0.MasterProductVolume, " & _
                " " & _
                " d0.UnitsPer20, d0.MasterUnitsPer20, d0.UnitsPer40, d0.MasterUnitsPer40, " & _
                " d0.UnitsPer40HC, d0.MasterUnitsPer40HC, d0.UnitsPer45, d0.MasterUnitsPer45, " & _
                " " & _
                " d0.InnerPackDescription, d0.MasterInnerPackDescription, d0.InnerPackingLength, d0.MasterInnerPackingLength, " & _
                " d0.InnerPackingWidth, d0.MasterInnerPackingWidth, d0.InnerPackingHeight, d0.MasterInnerPackingHeight, " & _
                " d0.InnerPackBarCodeType, d0.MasterInnerPackBarCodeType, d0.InnerPackBarCode, d0.MasterInnerPackBarCode, " & _
                " d0.InnerPackingGrossWeight, d0.MasterInnerPackingGrossWeight, d0.InnerPackingGrossVolume, d0.MasterInnerPackingGrossVolume, " & _
                " d0.InnerPackQuantity, d0.MasterInnerPackQuantity, d0.InnerPackingUnitsperInner, " & _
                " " & _
                " d0.MasterPackDescription, d0.MasterMasterPackDescription, d0.MasterPackingLength, d0.MasterMasterPackingLength, " & _
                " d0.MasterPackingWidth, d0.MasterMasterPackingWidth, d0.MasterPackingHeight, d0.MasterMasterPackingHeight, " & _
                " d0.MasterPackBarCodeType, d0.MasterMasterPackBarCodeType, d0.MasterPackBarCode, d0.MasterMasterPackBarCode, " & _
                " d0.MasterPackingGrossWeight, d0.MasterMasterPackingGrossWeight, d0.MasterPackingGrossVolume, d0.MasterMasterPackingGrossVolume, " & _
                " d0.MasterPackQuantity, d0.MasterMasterPackQuantity, " & _
                " " & _
                " d0.PalletPackDescription, d0.MasterPalletPackDescription, d0.PalletPackingLength, d0.MasterPalletPackingLength, " & _
                " d0.PalletPackingWidth, d0.MasterPalletPackingWidth, d0.PalletPackingHeight, d0.MasterPalletPackingHeight, " & _
                " d0.PalletBarCodeType, d0.MasterPalletBarCodeType, d0.PalletPackBarCode, d0.MasterPalletPackBarCode, " & _
                " d0.PalletPackingGrossWeight, d0.MasterPalletPackingGrossWeight, d0.PalletPackingGrossVolume, d0.MasterPalletPackingGrossVolume, " & _
                " d0.PalletPackQuantity, d0.MasterPalletPackQuantity, "
            ' -------------------------------------------------------------------------

            strQry &= " d0.ProductPicture, ISNULL(d0.ProductPictureAction,-1) As ProductPictureAction, ISNULL(d0.ProductPictureID,'') As ProductPictureID, " & _
                " d0.ProductPicture2, ISNULL(d0.ProductPicture2Action,-1) As ProductPicture2Action, ISNULL(d0.ProductPicture2ID,'') As ProductPicture2ID, " & _
                " d0.ProductPicture3, ISNULL(d0.ProductPicture3Action,-1) As ProductPicture3Action, ISNULL(d0.ProductPicture3ID,'') As ProductPicture3ID, " & _
                " " & _
                " d0.Comments, d0.MasterComments, ISNULL(d0.CommentAction,-1) As CommentAction, ISNULL(d0.SRCriticalRowId,'') As SRCriticalRowID, " & _
                " " & _
                " ColorCount = (Select Count(*) From EDIImportFileDataSR1 d1 Where d1.SR0RowID = d0.pRowID), " & _
                " IsMyTeam = (Select Count(*) From SubTeamDtl sd Where sd.SubTeamHdrID = d0.MRID And sd.UserID = '" & CommonFxn.User.ID & "'), " & _
                " pl.EDIType, sys.MainDescr as EDITypeDs, " & _
                " ISNULL(fl.EDIProfileID,'') As EDIProfileID, pl.ProfileName, " & _
                " fl.pRowID as FileLogID, ISNull(fl.EDIFileName,'') As EDIFileName, " & _
                " fl.ImportDt, fl.EDIFileCreationDate, fl.EDIFileModificationDate, fl.EDIFileSize, fl.EDIFileExtn, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(fl.EDIFileExtn)),'') As FileIcon, " & _
                " d0.recSkipDt, d0.recProcessDt, d0.recAddDt, d0.recUser, d0.recDt, ISNULL(um.UserName,'') As recUserName " & _
                " " & _
                " From EDIImportFileDataSR0 d0 " & _
                " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
                " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
                " Inner Join sysData22 sys on sys.GenID = '61' And sys.MainID = pl.EDIType " & _
                " " & _
                " Left Join AssoHeader Cust On Cust.pRowID = d0.CustomerID " & _
                " Left Join AssoHeader Vend On Vend.pRowID = d0.VendorID " & _
                " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = d0.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
                " Left Join TeamHdr Team On Team.pRowID = d0.TeamID " & _
                " Left Join SubTeamHeader stMR On stMR.pRowID = d0.MRID " & _
                " Left Join GenMst gdSeason On gdSeason.pGenRowID = d0.SeasonID " & _
                " " & _
                " left Join ItemMst ItemMst On ItemMst.pRowID = d0.SRItemID  " & _
                " Left Join GenMst gdProd On gdProd.pGenRowID = ItemMst.ProdID  " & _
                " Left Join vwMaterialMst mm On mm.pRowID = d0.BaseMaterialID " & _
                " Left Join GenMst gdCompos On gdCompos.pGenRowID = d0.CompositionID " & _
                " " & _
                " Left Join UserMaster um on um.pUserID = d0.recUser " & _
                " Where d0.pRowID = '" & strpRowID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtEDIHdr = DataSet.Tables(0)
            If dtEDIHdr.Rows.Count < 1 Then Return False
            ' ===============================================================================================

            ' ======== Load Addiional Data ==================================================================
            LoadExistingSRHeader()
            LoadColorDetails()

            IsColor = dtEDIHdr.Rows(0).Item("HasColors") > 0 And dtEDIHdr.Rows(0).Item("ColorCount") > 0
            IsImages = Trim(dtEDIHdr.Rows(0).Item("ProductPicture")) & Trim(dtEDIHdr.Rows(0).Item("ProductPicture2")) _
                & Trim(dtEDIHdr.Rows(0).Item("ProductPicture3")) <> ""
            IsComments = Trim(dtEDIHdr.Rows(0).Item("Comments")) <> ""
            ' ===============================================================================================

            '----- Set Mode -----------------------------------------------------------
            blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
            blnProcessTeam = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
            blnMap = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnLinkAnyPO = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014")
            If blnMap And IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) _
                    And IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then
                intMode = 2
            Else
                intMode = 0
            End If

            blnCanProcess = (blnProcess Or (blnProcessTeam And dtEDIHdr.Rows(0).Item("IsMyTeam") > 0)) _
                And dtEDIHdr.Rows(0).Item("IsMapped") = 1 _
                And IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) _
                And IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt"))
            If blnCanProcess And dtSRHdr.Rows.Count > 0 Then If dtSRHdr.Rows(0).Item("Status") > 0 Then blnCanProcess = False

            wzSRMapping.DisplaySideBar = dtEDIHdr.Rows(0).Item("MapOkayUpto") >= 2
            ' -------------------------------------------------------------------------

            ' ----- Audit Log ---------------------------------------------------------
            strAuditLog = "Created on " & Format(dtEDIHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            If dtEDIHdr.Rows(0).Item("recAddDt") < dtEDIHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtEDIHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            End If
            strAuditLog &= " by " & Trim(dtEDIHdr.Rows(0).Item("recUserName"))
            ' -------------------------------------------------------------------------

            If Not Page.IsPostBack Then
                wzSRMapping.ActiveStepIndex = System.Math.Min(3, dtEDIHdr.Rows(0).Item("MapOkayUpto") + 1)
            End If

            Return True
        End Function
        Private Sub LoadExistingSRHeader()
            '  If Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "" Then Exit Sub
            ' -- Load Existing SR Details ---------------------------------------------
            strQry = "Select d0.pRowID, d0.Status, d0.RecvdDt, d0.RqstDT, d0.ReqdDt, d0.VendorTargetDt, " & _
                " " & _
                " ISNULL(d0.CustomerID,'') As CustomerID, ISNULL(cust.DisplayName,'') as CustomerName, " & _
                " ISNULL(d0.CustDeptID,'') As DeptID, ISNULL(gdDept.MainDescr,'') as DeptName, " & _
                " ISNULL(d0.CustBuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerName, " & _
                " ISNULL(d0.VendorID,'') As VendorID, ISNULL(vend.DisplayName,'') as VendorName, " & _
                " " & _
                " ISNULL(d0.CustRefNo,'') As CustRefNo, ISNULL(d0.VenRefNo,'') As VenRefNo, ISNULL(d0.CustRefNo2,'') As CustRefNo2, " & _
                " ISNULL(ItemMst.ItemNo,'') As ItemNo, d0.ItemDescr, ISNULL(ItemMst.ItemDescr,'') As MasterItemDescr, " & _
                " " & _
                " ISNULL(d0.CurrencyID,'') As CurrencyID, " & _
                " CurrencyName = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                " ISNULL(d0.PriceTermID,'') As PriceTermID, " & _
                " PriceTermName = (Case ISNULL(GenP.Abbrv,'') When '' Then ISNULL(GenP.MainDescr,'') Else ISNULL(GenP.Abbrv,'') End), " & _
                " ISNULL(d0.SeasonID,'') As SeasonID, ISNULL(GenSea.MainDescR,'') as SeasonName, " & _
                " " & _
                " ISNULL(d0.TeamID, '') as TeamID, ISNULL(Team.TeamDescr,'') as TeamName, " & _
                " ISNULL(d0.MRTeam, '') as MRID, ISNULL(umMR.UserName,'') as MRName, " & _
                " ISNULL(d0.QRID, '') as QRID, ISNULL(umQR.UserName,'') as QRName, " & _
                " ISNULL(d0.LRID, '') as LRID, ISNULL(umLR.UserName,'') as LRName, " & _
                " ISNULL(d0.QPAID, '') as QPAID, ISNULL(umQPA.UserName,'') as QPAName, " & _
                " " & _
                " d0.OpWtDescr, d0.IDescr, d0.IDimn, d0.UPC, d0.UPCValue, d0.IWt, d0.ICBM, " & _
                " d0.ItQtyContainer1, d0.ItQtyContainer2, d0.ItQtyContainer3, d0.ItQtyContainer4, " & _
                " d0.IPDescr, d0.IPDimn, d0.InnerBarCode, d0.InnerBarCodeValue, d0.IPWt, d0.IPCBM, d0.IPQty, " & _
                " d0.OPDescr2, d0.OPDescr, d0.MstPackBarCode, d0.MstPackBarCodeValue, d0.OPWt, d0.OPCBM, d0.OPQty, " & _
                " d0.PalletDescr, d0.PalletDimn, d0.PalletBarCode, d0.PalletBarCodeValue, d0.PalletWt, d0.PalletCBM, d0.PalletQty, " & _
                " " & _
                " d0.recAddDt, d0.recUser, d0.recDt, ISNULL(um.UserName,'') As recUserName " & _
                " " & _
                " From SampleRqstHdr d0 " & _
                " Left Join AssoHeader Cust On Cust.pRowID = d0.CustomerID " & _
                " Left Join AssoHeader Vend On Vend.pRowID = d0.VendorID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = d0.CustBuyerID " & _
                " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = d0.CustDeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
                " " & _
                " Left Join TeamHdr Team On Team.pRowID = d0.TeamID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = d0.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = d0.QRID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = d0.LRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = d0.QPAID " & _
                " " & _
                " left Join ItemMst ItemMst On ItemMst.pRowID = d0.ItemID  " & _
                " Left Join GenMst gdProd On gdProd.pGenRowID = ItemMst.ProdID  " & _
                " " & _
                " Left Join GenMst GenC On GenC.pGenRowID = d0.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = d0.PriceTermID " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = d0.SeasonID " & _
                " Left Join UserMaster um on um.pUserID = d0.recUser " & _
                " Where d0.pRowID = '" & dtEDIHdr.Rows(0).Item("SampleRequestID") & "' "
            ' -------------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtSRHdr = DataSet.Tables(0)

        End Sub
        Private Sub LoadColorDetails()
            ' -- Load EDI SR Color Details --------------------------------------------
            strQry = " Select d1.pRowID, ISNULL(d1.SRColorDtlID,'') As SRColorDtlID, IsMapped, MappingString, " & _
                " ISNULL(d1.ColorID,'') As ColorID, d1.ColorDescr, ISNULL(gdColor.MainDescr,'') As MasterColorDescr, " & _
                " src.ColorID As SRColorID, ISNULL(srColor.MainDescr,'') As SRColorDescr, 0 as recDirty " & _
                " From EDIImportFileDataSR1 d1 " & _
                " Left Join GenMst gdColor On gdColor.pGenRowID = d1.ColorID " & _
                " Left Join SampleRqstColor src On src.pRowID = d1.SRColorDtlID " & _
                " Left Join GenMst srColor On srColor.pGenRowID = src.ColorID " & _
                " Where d1.SR0RowID = '" & Trim(dtEDIHdr.Rows(0).Item("pRowID")) & "' "
            ' -------------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtEDIDtl = DataSet.Tables(0)
        End Sub
#End Region

#Region " Display Data "
        Public Sub DisplayEDIDetails()
            ' ----------- EDI Profile & Status ---------------------------------------------
            Response.Write("<tr style='height: 22px'>")
            Response.Write("<td width='2%' nowrap class='BorderLeft BorderRight BorderBottom questions' valign='middle'>&nbsp;EDI Profile&nbsp;</td>")
            Response.Write("<td width='68%' colspan='3' class='BorderRight BorderBottom questions'>")
            Response.Write("" & dtEDIHdr.Rows(0).Item("EDITypeDs") & "")
            If Trim(dtEDIHdr.Rows(0).Item("ProfileName")) <> "" And Trim(dtEDIHdr.Rows(0).Item("ProfileName")) <> Trim(dtEDIHdr.Rows(0).Item("ProfileName")) Then
                Response.Write(" - " & dtEDIHdr.Rows(0).Item("ProfileName") & "")
            End If
            Response.Write("&nbsp;</td>")

            Dim strValue, strValue1, strTooltip As String
            strTooltip = ""
            If Not IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) Then
                strValue = "Processed on" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recProcessDt"), intDtFormat, True, True)
            ElseIf Not IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then
                strValue = "Skipped on" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recSkipDt"), intDtFormat, True, True)
            ElseIf Val(dtEDIHdr.Rows(0).Item("IsMapped")) = 1 Then
                strValue = "Mapped on" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recDt"), intDtFormat, True, True)
            Else
                strValue = "Pending" : strValue1 = CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("recAddDt"), intDtFormat, True, True)
                If Trim(dtEDIHdr.Rows(0).Item("MappingString")) <> "" And Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[Not Mapped] body=[" & Replace(Trim(dtEDIHdr.Rows(0).Item("MappingString")), "'", "&#039;") & "]'"
                End If
            End If

            Response.Write("<td nowrap width='2%' " & strTooltip & " class='BorderRight BorderBottom questions Bold' valign='middle'>")
            Response.Write("&nbsp;" & strValue & "")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='28%' nowrap class='BorderRight BorderBottom questions'>")
            Response.Write("" & strValue1 & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------

            ' ----------- EDI File & Imported On -------------------------------------------
            Response.Write("<tr style='height: 22px'>")
            Response.Write("<td width='2%' nowrap class='BorderLeft BorderRight BorderBottom questions' valign='middle'>&nbsp;EDI File&nbsp;</td>")
            Response.Write("<td colspan='3' width='68%'class='BorderRight BorderBottom questions'>")
            If Trim(dtEDIHdr.Rows(0).Item("EDIFileName")) <> "" Then
                strValue1 = "ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/" _
                    & Trim(dtEDIHdr.Rows(0).Item("EDIFileID")) & "." & Trim(dtEDIHdr.Rows(0).Item("EDIFileExtn")) & Chr(34) & ")"
                If Trim(dtEDIHdr.Rows(0).Item("FileIcon")) <> "" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                        & "images/" & Trim(dtEDIHdr.Rows(0).Item("FileIcon"))
                    Response.Write("<img style='CURSOR: pointer' alt='View EDI File' src='" & strValue & "' onclick='" & strValue1 & "' />&nbsp;")
                End If
                Response.Write("<a class='questions' href='javascript:" & strValue1 & "'>" & dtEDIHdr.Rows(0).Item("EDIFileName") & "</a>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questions' valign='middle'>&nbsp;Imported on&nbsp;</td>")
            Response.Write("<td width='28%' nowrap class='BorderRight BorderBottom questions'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("ImportDt"), intDtFormat, True, True) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------

        End Sub

#Region " Step 0 - Customer Vendor Details "
        Public Sub DisplayCustomerVendorDetails()
            If wzSRMapping.ActiveStepIndex <> 0 Then Exit Sub

            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' border='0'>")

            ' ----------- Customer -----------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ASSO" & Chr(34) & "," & Chr(34) & "01" & Chr(34) & ")'>Customer</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td colspan='3' width='77%' valign='top' class='BorderBottom questions'>")
            Response.Write("<input type='text' id='txtCustomer' name='txtCustomer' value='" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterCustomerName")), "'", "&#39;") & "' " _
                & " onclick='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", document.Form1.hdCustomerID.value )' " _
                & " readonly class='InputNoBorder AncHomePage' style='cursor: pointer; width:90%;' />")
            If Trim(dtEDIHdr.Rows(0).Item("CustomerName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("CustomerName")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><a class='Green' href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtSRHdr.Rows(0).Item("CustomerID") & Chr(34) & ")'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("CustomerName")) & "</a>")
            End If
            Response.Write("</td>")
            Response.Write("<td colspan='1' width='1%' valign='top' class='BorderRight BorderBottom questions'>")
            Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & Trim(dtEDIHdr.Rows(0).Item("CustomerID")) & "' />")
            If intMode > 0 Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "230" & Chr(34) & ", " & Chr(34) & "hdCustomerID" & Chr(34) & ", " & Chr(34) & "txtCustomer" & Chr(34) & ")' alt='Select a Customer' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5'>")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("<td nowrap width='20%' colspan='2' valign='middle' class='BorderRight BorderBottom questions'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------

            ' ----------- Vendor -----------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ASSO" & Chr(34) & "," & Chr(34) & "02" & Chr(34) & ")'>Vendor</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td colspan='3' width='77%' valign='top' class='BorderBottom questions'>")
            Response.Write("<input type='text' id='txtVendor' name='txtVendor' value='" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterVendorName")), "'", "&#39;") & "' " _
                & " onclick='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", document.Form1.hdVendorID.value )' " _
                & " readonly class='InputNoBorder AncHomePage' style='cursor: pointer; width:90%;' />")
            If Trim(dtEDIHdr.Rows(0).Item("VendorName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("VendorName")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><a class='Green' href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtSRHdr.Rows(0).Item("VendorID") & Chr(34) & ")'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("VendorName")) & "</a>")
            End If
            Response.Write("</td>")
            Response.Write("<td colspan='1' width='1%' valign='top' class='BorderRight BorderBottom questions'>")
            Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & Trim(dtEDIHdr.Rows(0).Item("VendorID")) & "' />")
            If intMode > 0 Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "232" & Chr(34) & ", " & Chr(34) & "hdVendorID" & Chr(34) & ", " & Chr(34) & "txtVendor" & Chr(34) & ")' alt='Select a Vendor' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5'>")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("<td nowrap width='20%' colspan='2' valign='middle' class='BorderRight BorderBottom questions'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
        Public Sub DisplayCustomerVendorView()
            If wzSRMapping.ActiveStepIndex <= 0 Then Exit Sub

            ' ----------- Customer & Vendor --------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td width='38%' valign='top' class='BorderBottom questions'>")
            Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtEDIHdr.Rows(0).Item("CustomerID") & Chr(34) & ")'> ")
            If Trim(dtEDIHdr.Rows(0).Item("MasterCustomerName")) <> "" Then
                Response.Write(Trim(dtEDIHdr.Rows(0).Item("MasterCustomerName")))
            Else
                Response.Write(Trim(dtEDIHdr.Rows(0).Item("CustomerName")))
            End If
            Response.Write("</a>&nbsp;</td>")

            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;Vendor&nbsp;</td>")
            Response.Write("<td colspan='3' width='58%' valign='top' class='BorderBottom questions'>")
            Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "Ven" & Chr(34) & ", " & Chr(34) & dtEDIHdr.Rows(0).Item("VendorID") & Chr(34) & ")'> ")
            If Trim(dtEDIHdr.Rows(0).Item("MasterVendorName")) <> "" Then
                Response.Write(Trim(dtEDIHdr.Rows(0).Item("MasterVendorName")))
            Else
                Response.Write(Trim(dtEDIHdr.Rows(0).Item("VendorName")))
            End If
            Response.Write("</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------
        End Sub
#End Region

#Region " Step 1 - Item Details "
        Public Sub DisplayItemDetails()
            If wzSRMapping.ActiveStepIndex <> 1 Then Exit Sub

            Dim strValue As String
            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' border='0'>")

            ' ----------- Item Ref -----------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='1%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ITEM" & Chr(34) & ")'>Item Ref</a>&nbsp;")
            Response.Write("</td>")
            strValue = Trim(dtEDIHdr.Rows(0).Item("ItemRef"))
            If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(Trim(dtEDIHdr.Rows(0).Item("ItemNo")), 2)
            Response.Write("<td width='23%' valign='top' class='BorderBottom questions'>")
            Response.Write("<input type='text' id='hdItemRef' name='hdItemRef' value='" & Replace(strValue, "'", "&#39;") & "' " _
                & " onchange='LoadItemDetails(1)' class='InputNoBorder questions Bold' style='width:100%' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' valign='top' class='BorderRight BorderBottom questions'>")
            Response.Write("<input type='hidden' id='hdItemID' name='hdItemID' value='" & Trim(dtEDIHdr.Rows(0).Item("SRItemID")) & "' />")
            Response.Write("<input type='hidden' id='hdItemDs' name='hdItemDs' value='" & Replace(Replace(Replace(Trim(dtEDIHdr.Rows(0).Item("MasterItemDescr")), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "") & "' />")
            Response.Write("<input type='text' id='hdItemRef2' name='hdItemRef2' value='' style='width:0px; height: 0px' onfocus='ItemSelected()' />")

            Response.Write("<input type='hidden' id='hdClientItemCode' name='hdClientItemCode' value='" & Replace(Trim(dtEDIHdr.Rows(0).Item("ClientItemCode")), "'", "&#39;") & "' />")
            Response.Write("<input type='hidden' id='hdClientItemDescr' name='hdClientItemDescr' value='" & Replace(Trim(dtEDIHdr.Rows(0).Item("ItemDescr")), "'", "&#39;") & "' />")
            Response.Write("<input type='hidden' name='hdProdID' id='hdProdID' value='' />")
            Response.Write("<input type='text' id='txtProdDescr' name='txtProdDescr' value='' readonly style='width:0px;height:0px' onfocus='javascript:ProductSelected2AddItem()' />")
            If intMode > 0 Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "ITHELP" & Chr(34) & ", " & Chr(34) & "hdItemID" & Chr(34) & ", " & Chr(34) & "hdItemRef2" & Chr(34) & ")' alt='Select an Item' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5'>")
                Response.Write("<img style='CURSOR: pointer; margin-left: 4px' onclick='OpenHelp(" & Chr(34) & "256" & Chr(34) & "," & Chr(34) & "hdProdID" & Chr(34) & ", " & Chr(34) & "txtProdDescr" & Chr(34) & ")' alt='Add an Item' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/add.gif' name='imgHelp' TabIndex='5' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            ' Customer Item Ref
            Response.Write("<td nowrap width='1%' valign='top' class='BorderRight BorderBottom questions'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17")) & "&nbsp;</td>")
            Response.Write("<td colspan='2' width='24%' valign='top' class='BorderRight BorderBottom questions'>")
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterClientItemCode"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("ClientItemCode"))
            Response.Write("<input type='text' id='txtClientItemCode' name='txtClientItemCode' value='" & Replace(strValue, "'", "&#39;") & "' " _
                & " " & IIf(intMode > 0, "", "readOnly") & " class='InputNoBorder questions' style='width:90%;' />")
            If Trim(dtEDIHdr.Rows(0).Item("ClientItemCode")) <> "" Then Response.Write("<span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("ClientItemCode")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("CustRefNo")) & "</span>")
            End If
            Response.Write("</td>")

            ' Vendor Item Ref
            Response.Write("<td nowrap width='1%' valign='top' class='BorderRight BorderBottom questions'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~18")) & "&nbsp;</td>")
            Response.Write("<td colspan='2' width='29%' valign='top' class='BorderRight BorderBottom questions'>")
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterVendorItemCode"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("VendorItemCode"))
            Response.Write("<input type='text' id='txtVendorItemCode' name='txtVendorItemCode' value='" & Replace(strValue, "'", "&#39;") & "' " _
                & " " & IIf(intMode > 0, "", "readOnly") & " class='InputNoBorder questions' style='width:90%;' />")
            If Trim(dtEDIHdr.Rows(0).Item("VendorItemCode")) <> "" Then Response.Write("<span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("VendorItemCode")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("VenRefNo")) & "</span>")
            End If
            Response.Write("</td>")

            ' HTS
            Response.Write("<td nowrap width='1%' valign='top' class='BorderRight BorderBottom questions'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~16")) & "&nbsp;</td>")
            Response.Write("<td colspan='2' width='19%' valign='top' class='BorderRight BorderBottom questions'>")
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterHTS"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("HTS"))
            Response.Write("<input type='text' id='txtHTS' name='txtHTS' value='" & Replace(strValue, "'", "&#39;") & "' " _
                & " " & IIf(intMode > 0, "", "readOnly") & " class='InputNoBorder questions' style='width:90%;' />")
            If Trim(dtEDIHdr.Rows(0).Item("HTS")) <> "" Then Response.Write("<span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("HTS")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("CustRefNo2")) & "</span>")
            End If
            Response.Write("</td>")

            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------

            ' ----------- Item Description -------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='1%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;Description&nbsp;</td>")
            Response.Write("<td colspan='11' width='99%' valign='top' class='BorderRight BorderBottom questions'>")
            Response.Write("<a id='spnItemDescr' class='questions Bold' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", document.Form1.hdItemID.value)'>")
            Response.Write("" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterItemDescr")), "'", "&#39;") & "</a>")
            If Trim(dtEDIHdr.Rows(0).Item("ItemDescr")) <> "" Then Response.Write("<br /><span class='silver Bold'>" & Trim(dtEDIHdr.Rows(0).Item("ItemDescr")) & "</span>")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>" & Trim(dtSRHdr.Rows(0).Item("ItemDescr")) & "</span>")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------

            ' ----------- Base Material & Composition --------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='1%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "MM" & Chr(34) & "," & Chr(34) & "02" & Chr(34) & ")'>Base Material</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td colspan='4' width='48%' valign='top' class='BorderBottom questions'>")
            Response.Write("<input type='text' id='txtBaseMaterial' name='txtBaseMaterial' value='" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterBaseMaterialName")), "'", "&#39;") & "' " _
                & " readonly class='InputNoBorder questions' style='width:90%;' />")
            If Trim(dtEDIHdr.Rows(0).Item("BaseMaterialName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("BaseMaterialName")) & "&nbsp;</span>")
            Response.Write("</td>")
            Response.Write("<td width='1%' valign='top' class='BorderRight BorderBottom questions'>")
            Response.Write("<input type='text' id='txtBaseMaterial2' name='txtBaseMaterial2' value='' style='width:0px; height: 0px' onfocus='BaseMaterialSelected()' />")
            Response.Write("<input type='hidden' name='hdBaseMaterialID' id='hdBaseMaterialID' value='" & Trim(dtEDIHdr.Rows(0).Item("BaseMaterialID")) & "' />")
            If intMode > 0 Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "MMH" & Chr(34) & ", " & Chr(34) & "hdBaseMaterialID" & Chr(34) & ", " & Chr(34) & "txtBaseMaterial2" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ")' alt='Select Base Material' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5'>")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' valign='top' class='BorderRight BorderBottom questions'>")
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) < 1 Then
                Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "130" & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>")
            End If
            Response.Write("Composition</a>&nbsp;</td>")
            Response.Write("<td colspan='1' width='28%' valign='top' class='BorderBottom questions'>")
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) < 1 Then
                Response.Write("<input type='text' id='txtComposition' name='txtComposition' value='" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterCompositionName")), "'", "&#39;") & "' " _
                    & " readonly class='InputNoBorder questions' style='width:90%;' />")
            Else
                strValue = Trim(dtEDIHdr.Rows(0).Item("MasterCompositionName"))
                If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("CompositionName"))
                Response.Write("<input type='text' id='txtComposition' name='txtComposition' value='" & Replace(strValue, "'", "&#39;") & "' " _
                    & " " & IIf(intMode > 0, "", "readOnly") & " class='InputNoBorder questions' style='width:90%;' />")
            End If
            If Trim(dtEDIHdr.Rows(0).Item("CompositionName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("CompositionName")) & "&nbsp;</span>")
            Response.Write("</td>")
            Response.Write("<td width='1%' valign='top' class='BorderRight BorderBottom questions'>")
            Response.Write("<input type='hidden' name='hdCompositionID' id='hdCompositionID' value='" & Trim(dtEDIHdr.Rows(0).Item("CompositionID")) & "' />")
            If intMode > 0 And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) < 1 Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "237" & Chr(34) & ", " & Chr(34) & "hdCompositionID" & Chr(34) & ", " & Chr(34) & "txtComposition" & Chr(34) & ")' alt='Select Base Material' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5'>")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            ' UOM
            Response.Write("<td nowrap width='1%' valign='top' class='BorderRight BorderBottom questions'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "050" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Unit</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td colspan='2' width='19%' valign='top' class='BorderRight BorderBottom questions'>")
            strValue = FrontObject.FillHTMLComboGenDef("cboMOQUnits", "050", dtEDIHdr.Rows(0).Item("MOQUnitsID"), _
                intMode > 0, "", "(Case lTrim(rTrim(Abbrv)) When '' Then lTrim(rTrim(MainDescr)) Else lTrim(rTrim(Abbrv)) End)", _
                "", "[Not Selected]", "", "100%")
            Response.Write(strValue & "<input type='hidden' name='hdMOQUnitsID' id='hdMOQUnitsID' value='" & dtEDIHdr.Rows(0).Item("MOQUnitsID") & "' />")
            If Trim(dtEDIHdr.Rows(0).Item("MOQUnits")) <> "" Then Response.Write("<span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MOQUnits")) & "&nbsp;</span>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------

            Response.Write("</table>")
        End Sub
        Public Sub DisplayItemView()
            If wzSRMapping.ActiveStepIndex <= 1 Then Exit Sub
            Dim strValue As String
            ' ----------- Item Ref -----------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;Item Ref&nbsp;</td>")
            Response.Write("<td width='38%' valign='top' class='BorderBottom questions'>")
            Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtEDIHdr.Rows(0).Item("SRItemID") & Chr(34) & ")'>")
            Response.Write(FrontObject.removeZeros(Trim(dtEDIHdr.Rows(0).Item("ItemNo")), 2) & "</a>&nbsp;</td>")

            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17")) & "&nbsp;</td>")
            Response.Write("<td width='28%' valign='top' class='BorderBottom questions'>")
            Response.Write(IIf(Trim(dtEDIHdr.Rows(0).Item("MasterClientItemCode")) <> "", Trim(dtEDIHdr.Rows(0).Item("MasterClientItemCode")), Trim(dtEDIHdr.Rows(0).Item("ClientItemCode"))) & "&nbsp;</td>")

            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~18")) & "&nbsp;</td>")
            Response.Write("<td width='28%' valign='top' class='BorderBottom questions'>")
            Response.Write(IIf(Trim(dtEDIHdr.Rows(0).Item("MasterVendorItemCode")) <> "", Trim(dtEDIHdr.Rows(0).Item("MasterVendorItemCode")), Trim(dtEDIHdr.Rows(0).Item("VendorItemCode"))) & "&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------

            ' ----------- Item Description ---------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;Description&nbsp;</td>")
            Response.Write("<td colspan='3' width='58%' valign='top' class='BorderBottom questions'>")
            Response.Write(Trim(dtEDIHdr.Rows(0).Item("MasterItemDescr")) & "&nbsp;</td>")

            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;" & strSRCaption & "&nbsp;</td>")
            Response.Write("<td width='28%' valign='top' class='BorderBottom questions'>")
            If Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) <> "" And dtSRHdr.Rows.Count > 0 Then
                Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "SRE" & Chr(34) & ", " & Chr(34) & dtEDIHdr.Rows(0).Item("SampleRequestID") & Chr(34) & ")'>")
                Response.Write(FrontObject.removeZeros(Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")), 3) & "</a>")
                strValue = IIf(dtSRHdr.Rows(0).Item("Status") = "20", "Approved", IIf(dtSRHdr.Rows(0).Item("Status") = "50", "Archieve", IIf(dtSRHdr.Rows(0).Item("Status") = "65", "Cancel", "")))
                If Trim(strValue) <> "" Then Response.Write("&nbsp;<sup class='ErrorMessage Bold'>" & strValue & "</sup>")
            Else
                Response.Write("<span class='ErrorMessage Bold'>New</span>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetItemDetails(ByVal strItemCode As String, Optional ByVal intCodeType As Int16 = 0) As String
            Dim strQry, strItemString As String
            Dim dsItem As DataSet

            strQry = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strItemCode) = "" Then Return ""

            '-- Load Item----------------------------------------
            strQry = " Select itm.pRowID As ItemID, itm.ItemNo, itm.IntroCode As ItemRef, itm.ItemDescr " & _
                " From Itemmst itm Where 1=1 "
            If intCodeType > 0 Then
                strQry &= " And (itm.IntroCode = '" & Replace(strItemCode, "'", "''") & "'   " & _
                    " Or itm.ItemNo = '" & Replace(strItemCode, "'", "''") & "' " & _
                    " Or itm.ItemNo = '" & Replace(FrontObject.PadZeros(strItemCode, 2), "'", "''") & "' " & _
                    " ) "
            Else
                strQry &= " And (itm.pRowID = '" & Replace(strItemCode, "'", "''") & "') "
            End If
            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            If Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) <> "" _
                    And Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) = Trim(strItemCode) Then
                strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemRef"))
            Else
                strItemString = FrontObject.removeZeros(dsItem.Tables(0).Rows(0).Item("ItemNo"), 2)
            End If
            strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemID")) _
                & "|" & strItemString _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ItemDescr"))

            Return strItemString
        End Function
#End Region

#Region " Step 2 - Team Details "
        Public Sub DisplayTeamDetails()
            If wzSRMapping.ActiveStepIndex <> 2 Then Exit Sub

            Dim strValue As String
            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' border='0'>")

            ' ----------- M R & Team ---------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;M R&nbsp;</td>")
            Response.Write("<td width='38%' valign='top' class='BorderRight BorderBottom questions'>")
            strValue = FrontObject.BuildHTMLCombo(LoadTeamInfo("01", dtEDIHdr.Rows(0).Item("CustomerID")), _
                "cboMR", dtEDIHdr.Rows(0).Item("MRID"), "javascript:MRSelected()", 0, _
                intMode > 0 And Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "", "100%")
            Response.Write(strValue & "<input type='hidden' name='hdMRID' id='hdMRID' value='" & dtEDIHdr.Rows(0).Item("MRID") & "' />")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("MRName")) & "&nbsp;</span>")
            End If
            Response.Write("</td>")
            Response.Write("<td width='2%' valign='top' class='BorderRight BorderBottom questions'>&nbsp;Team&nbsp;</td>")
            Response.Write("<td width='38%' valign='top' class='BorderRight BorderBottom questions'>")
            strValue = FrontObject.BuildHTMLCombo(LoadTeamInfo("99", dtEDIHdr.Rows(0).Item("MRID")), _
                "cboTeam", dtEDIHdr.Rows(0).Item("TeamID"), "javascript:TeamSelected()", 0, _
                intMode > 0 And Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "", "100%")
            Response.Write(strValue & "<input type='hidden' name='hdTeamID' id='hdTeamID' value='" & dtEDIHdr.Rows(0).Item("TeamID") & "' />")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("TeamName")) & "&nbsp;</span>")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------

            ' ----------- Department & Q R ---------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>")
            If dtEDIHdr.Rows(0).Item("HasDepartment") > 0 Then Response.Write("&nbsp;Department")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='38%' valign='top' class='BorderRight BorderBottom questions'>")
            If dtEDIHdr.Rows(0).Item("HasDepartment") > 0 Then
                strValue = FrontObject.FillHTMLComboCustomerDepartment("cboDept", dtEDIHdr.Rows(0).Item("CustomerID"), _
                    dtEDIHdr.Rows(0).Item("DeptID"), intMode > 0 And Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "", _
                    "", "", "", Not blnProcess, "100%")
            Else : strValue = "&nbsp;"
            End If
            Response.Write(strValue & "<input type='hidden' name='hdDeptID' id='hdDeptID' value='" & dtEDIHdr.Rows(0).Item("DeptID") & "' />")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("DeptName")) & "&nbsp;</span>")
            End If
            Response.Write("</td>")
            Response.Write("<td width='2%' valign='top' class='BorderRight BorderBottom questions'>&nbsp;Q R&nbsp;</td>")
            Response.Write("<td width='38%' valign='top' class='BorderRight BorderBottom questions'>")
            strValue = FrontObject.BuildHTMLCombo(LoadTeamInfo("03", dtEDIHdr.Rows(0).Item("TeamID"), "", "", "[Not Selected]"), _
                "cboQR", dtEDIHdr.Rows(0).Item("QRID"), "", 0, intMode > 0, "100%")
            Response.Write(strValue & "<input type='hidden' name='hdQRID' id='hdQRID' value='" & dtEDIHdr.Rows(0).Item("QRID") & "' />")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("QRName")) & "&nbsp;</span>")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------

            ' ----------- Buyer & L R --------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;Buyer&nbsp;</td>")
            Response.Write("<td width='38%' valign='top' class='BorderRight BorderBottom questions'>")
            strValue = FrontObject.BuildHTMLCombo(LoadTeamInfo("98", dtEDIHdr.Rows(0).Item("CustomerID"), "01", "", "[Not Selected]"), _
                "cboBuyer", dtEDIHdr.Rows(0).Item("BuyerID"), "", 0, intMode > 0, "100%")
            Response.Write(strValue & "<input type='hidden' name='hdBuyerID' id='hdBuyerID' value='" & dtEDIHdr.Rows(0).Item("BuyerID") & "' />")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("BuyerName")) & "&nbsp;</span>")
            End If
            Response.Write("</td>")
            Response.Write("<td width='2%' valign='top' class='BorderRight BorderBottom questions'>&nbsp;L R&nbsp;</td>")
            Response.Write("<td width='38%' valign='top' class='BorderRight BorderBottom questions'>")
            strValue = FrontObject.BuildHTMLCombo(LoadTeamInfo("02", dtEDIHdr.Rows(0).Item("TeamID"), "", "", "[Not Selected]"), _
                "cboLR", dtEDIHdr.Rows(0).Item("LRID"), "", 0, intMode > 0, "100%")
            Response.Write(strValue & "<input type='hidden' name='hdLRID' id='hdLRID' value='" & dtEDIHdr.Rows(0).Item("LRID") & "' />")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("LRName")) & "&nbsp;</span>")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------

            ' ----------- Season & QPA -----------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;Season&nbsp;</td>")
            Response.Write("<td width='38%' valign='top' class='BorderRight BorderBottom questions'>")
            strValue = FrontObject.FillHTMLComboGenDef("cboSeason", "005", Trim(dtEDIHdr.Rows(0).Item("SeasonID")), _
                intMode > 0, "", "", "", "[Not Selected]", "", "100%")
            Response.Write(strValue & "<input type='hidden' name='hdSeasonID' id='hdSeasonID' value='" & dtEDIHdr.Rows(0).Item("SeasonID") & "' />")
            If Trim(dtEDIHdr.Rows(0).Item("SeasonName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("SeasonName") & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("SeasonName")) & "&nbsp;</span>")
            End If
            Response.Write("</td>")
            Response.Write("<td width='2%' valign='top' class='BorderRight BorderBottom questions'>&nbsp;Q P A&nbsp;</td>")
            Response.Write("<td width='38%' valign='top' class='BorderRight BorderBottom questions'>")
            strValue = FrontObject.BuildHTMLCombo(LoadTeamInfo("04", dtEDIHdr.Rows(0).Item("TeamID"), "", "", "[Not Selected]"), _
                "cboQPA", dtEDIHdr.Rows(0).Item("QPAID"), "", 0, intMode > 0, "100%")
            Response.Write(strValue & "<input type='hidden' name='hdQPAID' id='hdQPAID' value='" & dtEDIHdr.Rows(0).Item("QPAID") & "' />")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("QPAName")) & "&nbsp;</span>")
            End If
            Response.Write("</td>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------

            Response.Write("</table>")
        End Sub
        Public Sub DisplayTeamView()
            If wzSRMapping.ActiveStepIndex <= 2 Then Exit Sub

            ' ----------- Item Ref -----------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;M R&nbsp;</td>")
            Response.Write("<td width='38%' valign='top' class='BorderBottom questions'>")
            Response.Write(Trim(dtEDIHdr.Rows(0).Item("MRName")) & "&nbsp;</td>")

            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;Team&nbsp;</td>")
            Response.Write("<td width='28%' valign='top' class='BorderBottom questions'>")
            Response.Write(Trim(dtEDIHdr.Rows(0).Item("TeamName")) & "&nbsp;</td>")

            Response.Write("<td nowrap width='2%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;" & IIf(dtEDIHdr.Rows(0).Item("HasDepartment") > 0, "Department", "Season") & "&nbsp;</td>")
            Response.Write("<td width='28%' valign='top' class='BorderBottom questions'>")
            If dtEDIHdr.Rows(0).Item("HasDepartment") > 0 Then
                Response.Write(Trim(dtEDIHdr.Rows(0).Item("DeptName")))
            Else
                Response.Write(Trim(dtEDIHdr.Rows(0).Item("MasterSeasonName")))
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetComboValue(ByVal strComboType As String, ByVal strParam1 As String, ByVal strParam2 As String, ByVal strParam3 As String, ByVal strNoneItem As String) As String
            Dim i As Integer
            Dim dt0 As DataTable
            Dim strReturnString As String = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")

            dt0 = LoadTeamInfo(strComboType, strParam1, strParam2, strParam3, strNoneItem)
            If dt0.Rows.Count < 1 Then Return ""

            ' ----------- Build String -------------------------------------------------------
            For i = 0 To dt0.Rows.Count - 1
                strReturnString &= IIf(Trim(strReturnString) <> "", "|", "") _
                    & Trim(dt0.Rows(i).Item("recDs")) & "~" & Trim(dt0.Rows(i).Item("recID"))
            Next
            ' --------------------------------------------------------------------------------
            Return strReturnString
        End Function
        Public Function LoadTeamInfo(ByVal strComboType As String, ByVal strParam1 As String, Optional ByVal strParam2 As String = "", Optional ByVal strParam3 As String = "", Optional ByVal strNoneItem As String = "") As DataTable
            Dim ds0 As DataSet

            ' ----------- Item Ref -----------------------------------------------------------
            Select Case strComboType
                Case "01"                   ' M R
                    strQry = " Select distinct sh.UserName As recDs, sh.pRowID As recID, 1 as recType  " & _
                        " From TeamAssociate ta " & _
                        " Inner join SubTeamHeader sh on sh.pRowID = ta.SubTeamID " & _
                        " Where ta.AssoID='" & Trim(strParam1) & "' "
                    If Trim(strParam3) <> "" Then strQry &= " And ta.DeptID='" & Trim(strParam2) & "' "
                    If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002") Then
                        strQry &= " And sh.pRowID in " & _
                            "           ( Select sd.SubTeamHdrID From SubTeamDtl sd " & _
                            "                       Where sd.SubTeamHdrID = sh.pRowID And sd.UserID = '" & CommonFxn.User.ID & "' " & _
                            "           ) "
                    End If

                    strQry &= " Order by recDs "

                Case "98"                   ' Asso Contact
                    strQry = " Select DisplayName as recDs, pRowID as recID, 1 as recType " & _
                        " From AssoContact " & _
                        " Where AssoMainID = '" & Trim(strParam2) & "' And AssoID  = '" & Trim(strParam1) & "' And recEnable=1 "
                    If Trim(strNoneItem) <> "" Then
                        strQry &= " UNION Select '" & Trim(strNoneItem) & "' As recDs, '' As recID, 0 as recType "
                    End If
                    strQry &= " Order By recType, recDs "

                Case "99"                   ' Team
                    strQry = " Select th.TeamDescr As recDs, th.pRowID As recID, 1 as recType  " & _
                        " From TeamDtl td  " & _
                        " Inner Join TeamHdr th on th.pRowID = td.TeamHdrID  " & _
                        " Where td.UserType = '01' And td.SubTeamID = '" & Trim(strParam1) & "' "
                    If Trim(strNoneItem) <> "" Then
                        strQry &= " UNION Select '" & Trim(strNoneItem) & "' As recDs, '' As recID, 0 as recType "
                    End If
                    strQry &= " Order By recType, recDs "

                Case Else                   ' Sub Team
                    strQry = " Select sh.UserName As recDs, sh.pRowID As recID, 1 as recType  " & _
                        " From SubTeamHeader sh  " & _
                        " Inner Join TeamDtl td On td.SubTeamID = sh.pRowID And td.TeamHdrID = '" & Trim(strParam1) & "'  " & _
                        " Where sh.UserType in ('" & Trim(strComboType) & "')  "
                    If Trim(strNoneItem) <> "" Then
                        strQry &= " UNION Select '" & Trim(strNoneItem) & "' As recDs, '' As recID, 0 as recType "
                    End If
                    strQry &= " Order By recType, recDs "
            End Select
            ds0 = CommonFxn.GetData(strQry)
            ' --------------------------------------------------------------------------------

            Return ds0.Tables(0)
        End Function
#End Region

#Region " Step 3 - Prices Details "
        Public Sub DisplayPriceDetails()
            If wzSRMapping.ActiveStepIndex <> 3 Then Exit Sub

            Dim strValue As String
            Dim dblValue As Double

            ' -- Load SR Rate Detials --------------------------------------------------------
            Dim dtRate As DataTable
            strQry = "Select Top 1 pRowID, QtyVolDescr, QtyVolume, QuotedPrice " & _
                  " From SampleRqstRate " & _
                  " Where SRID = '" & Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) & "' " & _
                  " Order by QtyVolDescr Desc, QtyVolume Desc "
            dtRate = CommonFxn.GetData(strQry).Tables(0)
            ' --------------------------------------------------------------------------------

            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' valign='top' border='0'>")

            ' ----------- Master MOQ & Price -------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop BorderRight questions'>&nbsp;Price&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questions Bold'>&nbsp;>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop BorderRight questions'>")
            dblValue = dtEDIHdr.Rows(0).Item("MasterMOQ")
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("MOQ"))
            Response.Write("<input type='text' id='txtMOQ' name='txtMOQ' value='" & Format(dblValue, "0") & "' " _
                & " " & IIf(intMode > 0, "", "readOnly") & " class='InputBorder questions' style='width:60px;text-align:right;' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop BorderRight questions'>")
            dblValue = dtEDIHdr.Rows(0).Item("MasterPrice")
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("Price"))
            Response.Write("<input type='text' id='txtPrice' name='txtPrice' value='" & Format(dblValue, "0.####") & "' " _
                & " " & IIf(intMode > 0, "", "readOnly") & " class='InputBorder questions' style='width:90px;text-align:right;' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='96%' valign='middle' class='BorderTop BorderRight questions'>&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----------- MOQ & Price --------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderRight questions'>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='questions Bold'>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRight questions'>")
            Response.Write("<span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MOQ")) & "&nbsp;</span>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRight questions'>")
            Response.Write("<span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("Price")) & "&nbsp;</span>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='96%' valign='middle' class='BorderRight questions'>&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----------- SR MOQ & Price -----------------------------------------------------
            If dtRate.Rows.Count > 0 Then
                Response.Write("<tr style='height: 20px'>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderRight questions'>&nbsp;</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='questions Bold'>&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRight questions'>")
                Response.Write("<span class='Green'>&nbsp;" & Format(dtRate.Rows(0).Item("QtyVolume"), "##,##0") & "</span>")
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRight questions'>")
                Response.Write("<span class='Green'>&nbsp;" & Format(dtRate.Rows(0).Item("QuotedPrice"), "##,##0.####") & "</span>")
                Response.Write("</td>")
                Response.Write("<td nowrap width='96%' valign='middle' class='BorderRight questions'>&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' --------------------------------------------------------------------------------

            ' ----------- Currency -----------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='1%' valign='top' class='BorderLeft BorderTop BorderRight questions'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "180" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Currency</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='3' width='1%' valign='middle' class='BorderTop BorderRight questions'>")
            strValue = FrontObject.FillHTMLComboGenDef("cboCurrency", "180", dtEDIHdr.Rows(0).Item("CurrencyID"), _
                intMode > 0, "", "MainDescr + (Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End)", _
                "", "[Not Selected]", "", "100%")
            Response.Write(strValue & "<input type='hidden' name='hdCurrencyID' id='hdCurrencyID' value='" & dtEDIHdr.Rows(0).Item("CurrencyID") & "' />")
            If Trim(dtEDIHdr.Rows(0).Item("CurrencyName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("CurrencyName") & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("CurrencyName")) & "&nbsp;</span>")
            End If
            Response.Write("</td>")
            Response.Write("<td nowrap width='96%' valign='middle' class='BorderTop BorderRight questions'>&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----------- Price Term ---------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='1%' valign='top' class='BorderLeft BorderTop BorderRight questions'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "165" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Price Term</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='3' width='1%' valign='middle' class='BorderTop BorderRight questions'>")
            strValue = FrontObject.FillHTMLComboGenDef("cboPriceTerm", "165", dtEDIHdr.Rows(0).Item("PriceTermID"), _
                intMode > 0, "", "(Case ISNULL(Abbrv,'') When '' Then ISNULL(MainDescr,'') Else ISNULL(Abbrv,'') End)", _
                "", "[Not Selected]", "", "100%")
            Response.Write(strValue & "<input type='hidden' name='hdPriceTermID' id='hdPriceTermID' value='" & dtEDIHdr.Rows(0).Item("PriceTermID") & "' />")
            If Trim(dtEDIHdr.Rows(0).Item("PriceTermName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIHdr.Rows(0).Item("PriceTermName") & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("PriceTermName")) & "&nbsp;</span>")
            End If
            Response.Write("</td>")
            Response.Write("<td nowrap width='96%' valign='middle' class='BorderTop BorderRight questions'>&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----------- Gap ----------------------------------------------------------------
            Response.Write("<tr><td colspan='5' class='BorderTop FourPX'>&nbsp;</td></tr>")
            ' --------------------------------------------------------------------------------

            Response.Write("</table>")
        End Sub
#End Region

#Region " Step 4 - Color Details "
        Public Sub DisplayColorDetails()
            If wzSRMapping.ActiveStepIndex <> 4 Or IsNothing(dtEDIDtl) Then Exit Sub

            Dim intLoop As Integer

            Response.Write("<table cellpadding='1' cellspacing='0' width='300px' border='0'>")

            ' ----------- Column Heading -----------------------------------------------------
            Response.Write("<tr class='silver' style='height: 20px'>")
            Response.Write("<td nowrap width='2%' align='right' valign='top' class='BrderRightWhite BorderTopWhite Bold'>&nbsp;</td>")
            Response.Write("<td nowrap colspan='2' width='98%' valign='top' class='BorderTopWhite questions Bold'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "010" & Chr(34) & "," & Chr(34) & Chr(34) & ")'>Color</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----------- Row Data -----------------------------------------------------------
            For intLoop = 0 To dtEDIDtl.Rows.Count - 1
                Response.Write("<tr style='height: 20px'>")
                Response.Write("<td nowrap width='2%' align='right' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;" & Format(intLoop + 1, "0") & ".&nbsp;</td>")

                Response.Write("<td nowrap width='96%' valign='top' class='BorderBottom questions'>")
                Response.Write("<input type='text' id='txtSRColorDescr' name='txtSRColorDescr' value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("MasterColorDescr")), "'", "&#39;") & "' " _
                    & " readonly class='InputNoBorder questions' style='width:90%;' />")
                If Trim(dtEDIDtl.Rows(intLoop).Item("ColorDescr")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIDtl.Rows(intLoop).Item("ColorDescr")) & "&nbsp;</span>")
                If Trim(dtEDIDtl.Rows(intLoop).Item("SRColorDtlID")) <> "" Then
                    If Trim(dtEDIDtl.Rows(intLoop).Item("ColorDescr")) <> "" Then
                        Response.Write("&nbsp;-&nbsp;")
                    Else : Response.Write("<br />")
                    End If
                    Response.Write("&nbsp;-&nbsp;<span class='ErrorMessage'>Existing</span>")
                End If
                Response.Write("</td>")

                Response.Write("<td nowrap width='2%' valign='top' class='BorderRight BorderBottom questions'>")
                Response.Write("<input type='hidden' name='hdSRColorID' id='hdSRColorID' value='" & Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) & "' />")
                Response.Write("<input type='hidden' name='hdEDIDtlRowID' id='hdEDIDtlRowID' value='" & Trim(dtEDIDtl.Rows(intLoop).Item("pRowID")) & "' />")
                Response.Write("<input type='hidden' name='hdSRColorDtlID' id='hdSRColorDtlID' value='" & Trim(dtEDIDtl.Rows(intLoop).Item("SRColorDtlID")) & "' />")
                If intMode > 0 Then
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenHelpIdx(" & Chr(34) & "252" & Chr(34) & ", " & intLoop & ", document.Form1.hdSRColorID, " & Chr(34) & "hdSRColorID" & Chr(34) & ", " & Chr(34) & "txtSRColorDescr" & Chr(34) & ")' alt='Select a Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                Response.Write("</tr>")
            Next
            ' --------------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
#End Region

#Region " Step 5 - Product Picture Details "
        Public Sub DisplayProductPictures()
            If wzSRMapping.ActiveStepIndex <> 5 Then Exit Sub

            Dim intLoop As Int16
            Dim arrImage(), strValue As String

            ' ----------- If No Pictures -----------------------------------------------------
            If Not IsImages Then
                Response.Write("<br /><span class='ErrorMessage Bold'>&nbsp;NO Product Picture(s)&nbsp;</span>")
                Exit Sub
            End If
            ' --------------------------------------------------------------------------------

            ' ----------- Initialize Variables -----------------------------------------------
            If Trim(dtEDIHdr.Rows(0).Item("ProductPicture")) <> "" Then
                If IsNothing(arrImage) Then
                    ReDim Preserve arrImage(0)
                Else : ReDim Preserve arrImage(arrImage.Length)
                End If
                arrImage(arrImage.Length - 1) = "ProductPicture"
            End If

            If Trim(dtEDIHdr.Rows(0).Item("ProductPicture2")) <> "" Then
                If IsNothing(arrImage) Then
                    ReDim Preserve arrImage(0)
                Else : ReDim Preserve arrImage(arrImage.Length)
                End If
                arrImage(arrImage.Length - 1) = "ProductPicture2"
            End If

            If Trim(dtEDIHdr.Rows(0).Item("ProductPicture3")) <> "" Then
                If IsNothing(arrImage) Then
                    ReDim Preserve arrImage(0)
                Else : ReDim Preserve arrImage(arrImage.Length)
                End If
                arrImage(arrImage.Length - 1) = "ProductPicture3"
            End If
            ' --------------------------------------------------------------------------------


            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' border='0'>")

            ' ----------- Column Heading -----------------------------------------------------
            Response.Write("<tr class='silver'>")
            Response.Write("<td nowrap colspan='4' width='34%' align='center' valign='middle' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;Action&nbsp;</td>")
            For intLoop = 0 To arrImage.Length - 1
                Response.Write("<td nowrap colspan='2' width='" & (66 / arrImage.Length) & "%' align='center' valign='middle' " _
                    & " class='BorderTopSilver BorderBottomSilver " & IIf(intLoop < arrImage.Length - 1, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>")

                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                    & "EDIImportImages\" & Trim(dtEDIHdr.Rows(0).Item(arrImage(intLoop)))
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                    & "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") _
                    & "&Width=120&Height=120"
                Response.Write("<img alt='' src='" & strValue & "' />")
                Response.Write("<br />&nbsp;" & Chr(intLoop + 65) & "&nbsp;")

                Response.Write("</td>")
            Next
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' -- Add Option ------------------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;</td>")
            Response.Write("<td colspan='3' width='32%' align='Left' valign='middle' class='BorderTop BorderRight questions'>&nbsp;Add Picture&nbsp;</td>")
            For intLoop = 0 To arrImage.Length - 1
                Response.Write("<td nowrap width='" & (33 / arrImage.Length) & "%' align='right' valign='middle' class='BorderTop questions'>")
                Response.Write("&nbsp;<input type='radio' id='rd" & arrImage(intLoop) & "Action' name='rd" & arrImage(intLoop) & "Action' value='0' " _
                    & IIf(dtEDIHdr.Rows(0).Item("" & arrImage(intLoop) & "Action") = 0, " checked ", "") & " " _
                    & IIf(intMode > 0, " onclick='SetPictureAction(0," & Chr(34) & arrImage(intLoop) & Chr(34) & ")' ", " disabled ") & " />")
                Response.Write("</td>")
                Response.Write("<td nowrap width='" & (33 / arrImage.Length) & "%' align='left' valign='middle' " _
                    & " class='BorderTop " & IIf(intLoop < arrImage.Length - 1, "BorderRight", "BorderRightSilver") & " questions'>")
                Response.Write("&nbsp;<a class='questext' " & IIf(intMode > 0, "href='javascript:SetPictureAction(0," & Chr(34) & arrImage(intLoop) & Chr(34) & ")'", "") & " />Add</a>&nbsp;")
                Response.Write("<input type='hidden' id='hd" & arrImage(intLoop) & "Action' name='hd" & arrImage(intLoop) & "Action' value='" & dtEDIHdr.Rows(0).Item("" & arrImage(intLoop) & "Action") & "' />")
                Response.Write("<input type='hidden' id='hd" & arrImage(intLoop) & "ID' name='hd" & arrImage(intLoop) & "ID' value='" & Trim(dtEDIHdr.Rows(0).Item("" & arrImage(intLoop) & "ID")) & "' />")
                Response.Write("</td>")
            Next
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' -- Skip Option -----------------------------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;</td>")
            Response.Write("<td colspan='3' width='32%' align='Left' valign='middle' class='BorderTop BorderRight questions'>&nbsp;Skip Picture&nbsp;</td>")
            For intLoop = 0 To arrImage.Length - 1
                Response.Write("<td nowrap width='" & (33 / arrImage.Length) & "%' align='right' valign='middle' class='BorderTop questions'>")
                Response.Write("&nbsp;<input type='radio' id='rd" & arrImage(intLoop) & "Action' name='rd" & arrImage(intLoop) & "Action' value='-1' " _
                    & IIf(dtEDIHdr.Rows(0).Item("" & arrImage(intLoop) & "Action") < 0, " checked ", "") & " " _
                    & IIf(intMode > 0, " onclick='SetPictureAction(1," & Chr(34) & arrImage(intLoop) & Chr(34) & ")' ", " disabled ") & " />")
                Response.Write("</td>")
                Response.Write("<td nowrap width='" & (33 / arrImage.Length) & "%' align='left' valign='middle' " _
                    & " class='BorderTop " & IIf(intLoop < arrImage.Length - 1, "BorderRight", "BorderRightSilver") & " questions'>")
                Response.Write("&nbsp;<a class='questext' " & IIf(intMode > 0, "href='javascript:SetPictureAction(1," & Chr(34) & arrImage(intLoop) & Chr(34) & ")'", "") & " />Skip</a>&nbsp;")
                Response.Write("</td>")
            Next
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' -- Update Option ---------------------------------------------------------------
            DisplaySRImages(arrImage)
            ' --------------------------------------------------------------------------------

            ' -- Gap -------------------------------------------------------------------------
            Response.Write("<tr><td nowrap colspan='" & (5 + (arrImage.Length * 2)) & "' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            ' --------------------------------------------------------------------------------

            Response.Write("</table>")
        End Sub
        Private Sub DisplaySRImages(ByVal arrImage() As String)
            If dtSRHdr.Rows.Count < 1 Then Exit Sub
            If Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "" Then Exit Sub

            Dim intLoop, intRow As Integer
            Dim strValue1 As String
            Dim dtImg As DataTable

            ' -- Load SR Image Detials ------------------------------------------------
            strQry = " Select pRowID, Title, ImageName, ImageExtn From SampleRqstImage " & _
                " Where SRID = '" & Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) & "' " & _
                " Order by pRowID "
            dtImg = CommonFxn.GetData(strQry).Tables(0)
            If dtImg.Rows.Count < 1 Then Exit Sub
            ' -------------------------------------------------------------------------

            ' -- Put Update Radio Option ----------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;</td>")
            Response.Write("<td colspan='3' width='32%' align='Left' valign='middle' class='BorderTop BorderRight questions'>&nbsp;Update Picture&nbsp;</td>")
            For intLoop = 0 To arrImage.Length - 1
                Response.Write("<td nowrap width='" & (33 / arrImage.Length) & "%' align='right' valign='middle' class='BorderTop questions'>")
                Response.Write("&nbsp;<input type='radio' id='rd" & arrImage(intLoop) & "Action' name='rd" & arrImage(intLoop) & "Action' value='1' " _
                    & IIf(dtEDIHdr.Rows(0).Item("" & arrImage(intLoop) & "Action") > 0, " checked ", "") & " " _
                    & IIf(intMode > 0, " onclick='SetPictureAction(2," & Chr(34) & arrImage(intLoop) & Chr(34) & ")' ", " disabled ") & " />")
                Response.Write("</td>")
                Response.Write("<td nowrap width='" & (33 / arrImage.Length) & "%' align='left' valign='middle' " _
                    & " class='BorderTop " & IIf(intLoop < arrImage.Length - 1, "BorderRight", "BorderRightSilver") & " questions'>")
                Response.Write("&nbsp;<a class='questext' " & IIf(intMode > 0, "href='javascript:SetPictureAction(2," & Chr(34) & arrImage(intLoop) & Chr(34) & ")'", "") & " />Update</a>&nbsp;")
                Response.Write("</td>")
            Next
            Response.Write("</tr>")
            ' -------------------------------------------------------------------------

            ' =========== Show SR Pictures ===================================================
            For intRow = 0 To dtImg.Rows.Count - 1
                Response.Write("<tr style='height: 20px'>")
                Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;</td>")
                Response.Write("<td nowrap width='2%' align='right' valign='top' class='BorderTop questions'>&nbsp;" & Format(intRow + 1, "0") & ".&nbsp;</td>")
                Response.Write("<td colspan='2' width='30%' align='Left' valign='top' class='BorderTop BorderRight questions'>")
                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                            & "SRImage\" & Trim(dtImg.Rows(intRow).Item("ImageName"))
                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                           "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue1, "/", "!~|") & _
                           "&Width=80&Height=80"
                Response.Write("<img style='CURSOR: pointer' onclick='' alt='View Image' src='" & strValue1 & "' />")
                Response.Write("</td>")
                For intLoop = 0 To arrImage.Length - 1
                    Response.Write("<td nowrap width='" & (33 / arrImage.Length) & "%' align='right' valign='middle' class='BorderTop questions'>&nbsp;</td>")
                    Response.Write("<td nowrap width='" & (33 / arrImage.Length) & "%' align='left' valign='middle' " _
                        & " class='BorderTop " & IIf(intLoop < arrImage.Length - 1, "BorderRight", "BorderRightSilver") & " questions'>")
                    Response.Write("&nbsp;")
                    Response.Write("<span id='spn" & arrImage(intLoop) & "Action' " _
                        & " style='" & IIf(dtEDIHdr.Rows(0).Item("" & arrImage(intLoop) & "Action") > 0, "", "display:none;") & "'>")
                    Response.Write("<input type='radio' id='rd" & arrImage(intLoop) & "ID' name='rd" & arrImage(intLoop) & "ID' " _
                        & " value='" & Trim(dtImg.Rows(intRow).Item("pRowID")) & "' " _
                        & IIf(dtEDIHdr.Rows(0).Item("" & arrImage(intLoop) & "ID") = Trim(dtImg.Rows(intRow).Item("pRowID")), " checked ", "") & " " _
                        & IIf(intMode > 0, " onclick='SetPictureUpdateAction(" & intRow & ", " & Chr(34) & arrImage(intLoop) & Chr(34) & ")' ", " disabled ") & " />")
                    Response.Write("&nbsp;<a class='questext' " & IIf(intMode > 0, "href='javascript:SetPictureUpdateAction(" & intRow & ", " & Chr(34) & arrImage(intLoop) & Chr(34) & ")'", "") & " />")
                    Response.Write("Replace <span class='ErrorMessage Bold'>" & Format(intRow + 1, "0") & "</span> with <span class='ErrorMessage Bold'>" & Chr(intLoop + 65) & "</span>.</a>&nbsp;")
                    Response.Write("</span></td>")
                Next
                Response.Write("</tr>")
            Next
            ' ================================================================================

        End Sub
#End Region

#Region " Step 6 - Logistic Details "
        Public Sub DisplayLogisticDetails()
            If wzSRMapping.ActiveStepIndex <> 6 Then Exit Sub

            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' border='0'>")

            Dim dblValue As Double
            Dim strValue, arrVal() As String

            ' =========== Column Heading ======================================================================================
            ' ----------- Row 1 --------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' rowspan='3' colspan='2' width='55%' class='BorderTopSilver BorderLeftSilver Bold XXSmall'>Description</td>")
            Response.Write("<td nowrap align='center' valign='middle' colspan='5' width='30%' class='BorderTopSilver BorderLeft Bold XXSmall'>&nbsp;Dimensions&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' rowspan='3' colspan='2' width='2%' class=' BorderTopSilver BorderLeft Bold XXSmall'>&nbsp;Barcode</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='2%' class='BorderTopSilver BorderLeft Bold XXSmall'>&nbsp;Weight&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='1%' class='BorderTopSilver BorderLeft Bold XXSmall'>&nbsp;&nbsp;&nbsp;CBM&nbsp;&nbsp;&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='1%' class='BorderTopSilver BorderLeft Bold XXSmall'>&nbsp;Qty&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' colspan='4' rowspan='2' width='4%' class='BorderTopSilver BorderLeft BorderRight Bold XXSmall'>&nbsp;Loadability&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----------- Row 2 - Measurement & Weight Units ---------------------------------
            If dtSRHdr.Rows.Count > 0 Then
                arrVal = Split(dtSRHdr.Rows(0).Item("OPDescr"), "x")
                If arrVal.Length < 4 Then ReDim Preserve arrVal(3)
            End If
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' colspan='5' width='30%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='hidden' id='hdMeasurementUnit' name='hdMeasurementUnit' value='" & dtEDIHdr.Rows(0).Item("MeasurementUnitID") & "' />")
            Response.Write("<input type=radio id='rdMeasurementUnit' name='rdMeasurementUnit' value='0' " _
                & " " & IIf(dtEDIHdr.Rows(0).Item("MeasurementUnitID") <= 0, " checked ", "") & " " _
                & IIf(intMode > 0, " onclick='SetRadioValue(document.Form1.rdMeasurementUnit[0].value,document.Form1.hdMeasurementUnit)' ", " disabled ") & " TabIndex='21' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdMeasurementUnit[0],document.Form1.hdMeasurementUnit)'", "") & " />inches</a>")
            Response.Write("&nbsp;")
            Response.Write("<input type=radio id='rdMeasurementUnit' name='rdMeasurementUnit' value='1' " _
                & " " & IIf(dtEDIHdr.Rows(0).Item("MeasurementUnitID") > 0, " checked ", "") & " " _
                & IIf(intMode > 0, " onclick='SetRadioValue(document.Form1.rdMeasurementUnit[1].value,document.Form1.hdMeasurementUnit)' ", " disabled ") & " TabIndex='22' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdMeasurementUnit[1],document.Form1.hdMeasurementUnit)'", "") & " />cms</a>")
            If Trim(dtEDIHdr.Rows(0).Item("MeasurementUnit")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MeasurementUnit")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & IIf(Val(arrVal(0)) > 0, "cms", "inches") & "</span>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='hidden' id='hdWeightUnit' name='hdWeightUnit' value='" & dtEDIHdr.Rows(0).Item("WeightUnitID") & "' />")
            Response.Write("<input type=radio id='rdWeightUnit' name='rdWeightUnit' value='0' " _
                & " " & IIf(dtEDIHdr.Rows(0).Item("WeightUnitID") <= 0, " checked ", "") & " " _
                & IIf(intMode > 0, " onclick='SetRadioValue(document.Form1.rdWeightUnit[0].value,document.Form1.hdWeightUnit)' ", " disabled ") & " TabIndex='31' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdWeightUnit[0],document.Form1.hdWeightUnit)'", "") & " />Kgs</a>")
            Response.Write("&nbsp;")
            Response.Write("<input type=radio id='rdWeightUnit' name='rdWeightUnit' value='1' " _
                & " " & IIf(dtEDIHdr.Rows(0).Item("WeightUnitID") > 0, " checked ", "") & " " _
                & IIf(intMode > 0, " onclick='SetRadioValue(document.Form1.rdWeightUnit[1].value,document.Form1.hdWeightUnit)' ", " disabled ") & " TabIndex='32' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdWeightUnit[1],document.Form1.hdWeightUnit)'", "") & " />Lbs</a>")
            If Trim(dtEDIHdr.Rows(0).Item("WeightUnit")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("WeightUnit")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                Response.Write("<br /><span class='Green'>&nbsp;" & IIf(dtSRHdr.Rows(0).Item("OpWtDescr") > 0, "Lbl", "Kgs") & "</span>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----------- Row 3 - Measurement & Loadability ----------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeft BorderTop Bold XXSmall'>&nbsp;L&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTop Bold XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTop Bold XXSmall'>&nbsp;W&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTop Bold XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderTop Bold XXSmall'>&nbsp;H&nbsp;</td>")


            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeft BorderTop  Bold XXSmall'>&nbsp;20 FT&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeft BorderTop  Bold XXSmall'>&nbsp;40 FT&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeft BorderTop Bold XXSmall'>&nbsp;40 HQ&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeft BorderRight BorderTop Bold XXSmall'>&nbsp;45 FT&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------
            ' =================================================================================================================

            ' =========== Product / Item ======================================================================================
            If dtSRHdr.Rows.Count > 0 Then
                arrVal = Split(dtSRHdr.Rows(0).Item("IDimn"), "x")
                If arrVal.Length < 4 Then ReDim Preserve arrVal(3)
            End If
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='top' width='10%' class='BorderTop BorderLeftSilver XXSmall Bold'>Item</td>")

            ' ----------- Description --------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductPackDescription"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("ProductPackDescription"))
            Response.Write("<td nowrap align='left' valign='top' width='45%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtProductPackDescription' name='txtProductPackDescription' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='102' />")
            If Trim(dtEDIHdr.Rows(0).Item("ProductPackDescription")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("ProductPackDescription")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("IDescr")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("IDescr")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Length -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductLength"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("ProductLength"))
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtProductLength' name='txtProductLength' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='104' />")
            If Trim(dtEDIHdr.Rows(0).Item("ProductLength")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("ProductLength")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(1)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(1)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Width --------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductWidth"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("ProductWidth"))
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTop XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtProductWidth' name='txtProductWidth' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='106' />")
            If Trim(dtEDIHdr.Rows(0).Item("ProductWidth")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("ProductWidth")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(2)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(2)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Height -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductHeight"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("ProductHeight"))
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTop XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtProductHeight' name='txtProductHeight' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='108' />")
            If Trim(dtEDIHdr.Rows(0).Item("ProductHeight")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("ProductHeight")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(3)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(3)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Bar Code Type ------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductBarCodeType"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("ProductBarCodeType"))
            If Trim(strValue) = "" Then strValue = "UPC"
            Response.Write("<td nowrap align='left' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtProductBarCodeType' name='txtProductBarCodeType' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px' TabIndex='112' />")
            If Trim(dtEDIHdr.Rows(0).Item("ProductBarCodeType")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("ProductBarCodeType")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("UPC")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("UPC")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Bar Code -----------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductBarCode"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("ProductBarCode"))
            Response.Write("<td nowrap align='left' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtProductBarCode' name='txtProductBarCode' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:110px' TabIndex='114' />")
            If Trim(dtEDIHdr.Rows(0).Item("ProductBarCode")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("ProductBarCode")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("UPCValue")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("UPCValue")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Weight -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductWeight"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("ProductWeight"))
            Response.Write("<td nowrap align='right' valign='top' width='2%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtProductWeight' name='txtProductWeight' value='" & Format(dblValue, "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='122' />")
            If Trim(dtEDIHdr.Rows(0).Item("ProductWeight")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("ProductWeight")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("IWt") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("IWt"), "##0.###") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Volume -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductVolume"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("ProductVolume"))
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtProductVolume' name='txtProductVolume' value='" & Format(dblValue, "##0.####") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='124' />")
            If Trim(dtEDIHdr.Rows(0).Item("ProductVolume")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("ProductVolume")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("ICBM") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("ICBM"), "##0.####") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Qty ----------------------------------------------------------------
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop'>")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Loadability - 20 feet ----------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterUnitsPer20"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("UnitsPer20"))
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtUnitsPer20' name='txtUnitsPer20' value='" & Format(dblValue, "##0") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='134' />")
            If Trim(dtEDIHdr.Rows(0).Item("UnitsPer20")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("UnitsPer20")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("ItQtyContainer1") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("ItQtyContainer1"), "##0") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Loadability - 40 feet ----------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterUnitsPer40"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("UnitsPer40"))
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtUnitsPer40' name='txtUnitsPer40' value='" & Format(dblValue, "##0") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='136' />")
            If Trim(dtEDIHdr.Rows(0).Item("UnitsPer40")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("UnitsPer40")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("ItQtyContainer2") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("ItQtyContainer2"), "##0") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Loadability - 40 feet HQ -------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterUnitsPer40HC"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("UnitsPer40HC"))
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtUnitsPer40HC' name='txtUnitsPer40HC' value='" & Format(dblValue, "##0") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='138' />")
            If Trim(dtEDIHdr.Rows(0).Item("UnitsPer40HC")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("UnitsPer40HC")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("ItQtyContainer3") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("ItQtyContainer3"), "##0") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Loadability - 45 feet ----------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterUnitsPer45"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("UnitsPer45"))
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop BorderRightSilver XXSmall'>")
            Response.Write("<input type='text' id='txtUnitsPer45' name='txtUnitsPer45' value='" & Format(dblValue, "##0") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:50px;text-align:right' TabIndex='140' />")
            If Trim(dtEDIHdr.Rows(0).Item("UnitsPer45")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("UnitsPer45")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("ItQtyContainer4") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("ItQtyContainer4"), "##0") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            Response.Write("</tr>")
            ' =================================================================================================================

            ' =========== Inner Pack ==========================================================================================
            If dtSRHdr.Rows.Count > 0 Then
                arrVal = Split(dtSRHdr.Rows(0).Item("IPDimn"), "x")
                If arrVal.Length < 4 Then ReDim Preserve arrVal(3)
            End If
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='top' width='10%' class='BorderTop BorderLeftSilver XXSmall Bold'>Inner Pack</td>")

            ' ----------- Description --------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackDescription"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("InnerPackDescription"))
            Response.Write("<td nowrap align='left' valign='top' width='45%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtInnerPackDescription' name='txtInnerPackDescription' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='152' />")
            If Trim(dtEDIHdr.Rows(0).Item("InnerPackDescription")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("InnerPackDescription")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("IPDescr")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("IPDescr")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Length -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackingLength"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackingLength"))
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtInnerPackingLength' name='txtInnerPackingLength' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='154' />")
            If Trim(dtEDIHdr.Rows(0).Item("InnerPackingLength")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("InnerPackingLength")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(1)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(1)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Width --------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackingWidth"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackingWidth"))
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTop XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtInnerPackingWidth' name='txtInnerPackingWidth' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='156' />")
            If Trim(dtEDIHdr.Rows(0).Item("InnerPackingWidth")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("InnerPackingWidth")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(2)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(2)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Height -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackingHeight"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackingHeight"))
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTop XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtInnerPackingHeight' name='txtInnerPackingHeight' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='158' />")
            If Trim(dtEDIHdr.Rows(0).Item("InnerPackingHeight")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("InnerPackingHeight")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(3)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(3)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Bar Code Type ------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackBarCodeType"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("InnerPackBarCodeType"))
            If Trim(strValue) = "" Then strValue = "UPC"
            Response.Write("<td nowrap align='left' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtInnerPackBarCodeType' name='txtInnerPackBarCodeType' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px' TabIndex='162' />")
            If Trim(dtEDIHdr.Rows(0).Item("InnerPackBarCodeType")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("InnerPackBarCodeType")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("InnerBarCode")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("InnerBarCode")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Bar Code -----------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackBarCode"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("InnerPackBarCode"))
            Response.Write("<td nowrap align='left' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtInnerPackBarCode' name='txtInnerPackBarCode' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:110px' TabIndex='164' />")
            If Trim(dtEDIHdr.Rows(0).Item("InnerPackBarCode")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("InnerPackBarCode")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("InnerBarCodeValue")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("InnerBarCodeValue")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Weight -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossWeight"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackingGrossWeight"))
            Response.Write("<td nowrap align='right' valign='top' width='2%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtInnerPackingGrossWeight' name='txtInnerPackingGrossWeight' value='" & Format(dblValue, "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='172' />")
            If Trim(dtEDIHdr.Rows(0).Item("InnerPackingGrossWeight")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("InnerPackingGrossWeight")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("IPWt") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("IPWt"), "##0.###") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Volume -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossVolume"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackingGrossVolume"))
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtInnerPackingGrossVolume' name='txtInnerPackingGrossVolume' value='" & Format(dblValue, "##0.####") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='174' />")
            If Trim(dtEDIHdr.Rows(0).Item("InnerPackingGrossVolume")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("InnerPackingGrossVolume")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("IPCBM") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("IPCBM"), "##0.####") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Qty ----------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackQuantity"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackQuantity"))
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtInnerPackQuantity' name='txtInnerPackQuantity' value='" & Format(dblValue, "##0") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='176' />")
            If Trim(dtEDIHdr.Rows(0).Item("InnerPackQuantity")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("InnerPackQuantity")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("IPQty") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("IPQty"), "##0") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Loadability --------------------------------------------------------
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop BorderRightSilver'>&nbsp;</td>")
            ' --------------------------------------------------------------------------------

            Response.Write("</tr>")
            ' =================================================================================================================

            ' =========== Master Pack =========================================================================================
            If dtSRHdr.Rows.Count > 0 Then
                arrVal = Split(dtSRHdr.Rows(0).Item("OPDescr"), "x")
                If arrVal.Length < 4 Then ReDim Preserve arrVal(3)
            End If
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='top' width='10%' class='BorderTop BorderLeftSilver XXSmall Bold'>Master Pack</td>")

            ' ----------- Description --------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackDescription"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPackDescription"))
            Response.Write("<td nowrap align='left' valign='top' width='45%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtMasterPackDescription' name='txtMasterPackDescription' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='202' />")
            If Trim(dtEDIHdr.Rows(0).Item("MasterPackDescription")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MasterPackDescription")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("OPDescr2")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("OPDescr2")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Length -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackingLength"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackingLength"))
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtMasterPackingLength' name='txtMasterPackingLength' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='204' />")
            If Trim(dtEDIHdr.Rows(0).Item("MasterPackingLength")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MasterPackingLength")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(1)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(1)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Width --------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackingWidth"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackingWidth"))
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTop XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtMasterPackingWidth' name='txtMasterPackingWidth' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='206' />")
            If Trim(dtEDIHdr.Rows(0).Item("MasterPackingWidth")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MasterPackingWidth")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(2)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(2)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Height -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackingHeight"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackingHeight"))
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTop XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtMasterPackingHeight' name='txtMasterPackingHeight' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='208' />")
            If Trim(dtEDIHdr.Rows(0).Item("MasterPackingHeight")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MasterPackingHeight")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(3)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(3)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Bar Code Type ------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackBarCodeType"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPackBarCodeType"))
            If Trim(strValue) = "" Then strValue = "UPC"
            Response.Write("<td nowrap align='left' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtMasterPackBarCodeType' name='txtMasterPackBarCodeType' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px' TabIndex='212' />")
            If Trim(dtEDIHdr.Rows(0).Item("MasterPackBarCodeType")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MasterPackBarCodeType")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("MstPackBarCode")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("MstPackBarCode")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Bar Code -----------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackBarCode"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPackBarCode"))
            Response.Write("<td nowrap align='left' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtMasterPackBarCode' name='txtMasterPackBarCode' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:110px' TabIndex='214' />")
            If Trim(dtEDIHdr.Rows(0).Item("MasterPackBarCode")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MasterPackBarCode")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("MstPackBarCodeValue")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("MstPackBarCodeValue")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Weight -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossWeight"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackingGrossWeight"))
            Response.Write("<td nowrap align='right' valign='top' width='2%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtMasterPackingGrossWeight' name='txtMasterPackingGrossWeight' value='" & Format(dblValue, "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='222' />")
            If Trim(dtEDIHdr.Rows(0).Item("MasterPackingGrossWeight")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MasterPackingGrossWeight")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("OPWt") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("OPWt"), "##0.###") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Volume -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossVolume"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackingGrossVolume"))
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtMasterPackingGrossVolume' name='txtMasterPackingGrossVolume' value='" & Format(dblValue, "##0.####") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='224' />")
            If Trim(dtEDIHdr.Rows(0).Item("MasterPackingGrossVolume")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MasterPackingGrossVolume")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("OPCBM") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("OPCBM"), "##0.####") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Qty ----------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackQuantity"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackQuantity"))
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtMasterPackQuantity' name='txtMasterPackQuantity' value='" & Format(dblValue, "##0") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='226' />")
            If Trim(dtEDIHdr.Rows(0).Item("MasterPackQuantity")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("MasterPackQuantity")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("OPQty") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("OPQty"), "##0") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Loadability --------------------------------------------------------
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop BorderRightSilver'>&nbsp;</td>")
            ' --------------------------------------------------------------------------------

            Response.Write("</tr>")
            ' =================================================================================================================

            ' =========== Pallet ==============================================================================================
            If dtSRHdr.Rows.Count > 0 Then
                arrVal = Split(dtSRHdr.Rows(0).Item("PalletDimn"), "x")
                If arrVal.Length < 4 Then ReDim Preserve arrVal(3)
            End If
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='top' width='10%' class='BorderTop BorderLeftSilver XXSmall Bold'>Pallet</td>")

            ' ----------- Description --------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackDescription"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("PalletPackDescription"))
            Response.Write("<td nowrap align='left' valign='top' width='45%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtPalletPackDescription' name='txtPalletPackDescription' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='252' />")
            If Trim(dtEDIHdr.Rows(0).Item("PalletPackDescription")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PalletPackDescription")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("PalletDescr")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("PalletDescr")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Length -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackingLength"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingLength"))
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtPalletPackingLength' name='txtPalletPackingLength' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='254' />")
            If Trim(dtEDIHdr.Rows(0).Item("PalletPackingLength")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PalletPackingLength")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(1)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(1)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Width --------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackingWidth"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingWidth"))
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTop XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtPalletPackingWidth' name='txtPalletPackingWidth' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='256' />")
            If Trim(dtEDIHdr.Rows(0).Item("PalletPackingWidth")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PalletPackingWidth")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(2)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(2)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Height -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackingHeight"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingHeight"))
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTop XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='top' width='9%' class='BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtPalletPackingHeight' name='txtPalletPackingHeight' value='" & Format(dblValue, "##0.##") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='258' />")
            If Trim(dtEDIHdr.Rows(0).Item("PalletPackingHeight")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PalletPackingHeight")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Val(arrVal(3)) > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(Val(arrVal(3)), "##0.##") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Bar Code Type ------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletBarCodeType"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("PalletBarCodeType"))
            If Trim(strValue) = "" Then strValue = "UPC"
            Response.Write("<td nowrap align='left' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtPalletBarCodeType' name='txtPalletBarCodeType' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px' TabIndex='262' />")
            If Trim(dtEDIHdr.Rows(0).Item("PalletBarCodeType")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PalletBarCodeType")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("PalletBarCode")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("PalletBarCode")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Bar Code -----------------------------------------------------------
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackBarCode"))
            If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("PalletPackBarCode"))
            Response.Write("<td nowrap align='left' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtPalletPackBarCode' name='txtPalletPackBarCode' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:110px' TabIndex='264' />")
            If Trim(dtEDIHdr.Rows(0).Item("PalletPackBarCode")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PalletPackBarCode")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If Trim(dtSRHdr.Rows(0).Item("PalletBarCode")) <> "" Then Response.Write("<br /><span class='Green'>&nbsp;" & Trim(dtSRHdr.Rows(0).Item("PalletBarCodeValue")) & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Weight -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossWeight"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingGrossWeight"))
            Response.Write("<td nowrap align='right' valign='top' width='2%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtPalletPackingGrossWeight' name='txtPalletPackingGrossWeight' value='" & Format(dblValue, "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='272' />")
            If Trim(dtEDIHdr.Rows(0).Item("PalletPackingGrossWeight")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PalletPackingGrossWeight")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("PalletWt") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("PalletWt"), "##0.###") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Volume -------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossVolume"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingGrossVolume"))
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtPalletPackingGrossVolume' name='txtPalletPackingGrossVolume' value='" & Format(dblValue, "##0.####") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='274' />")
            If Trim(dtEDIHdr.Rows(0).Item("PalletPackingGrossVolume")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PalletPackingGrossVolume")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("PalletCBM") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("PalletCBM"), "##0.####") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Qty ----------------------------------------------------------------
            dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackQuantity"))
            If dblValue <= 0 Then dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingGrossVolume"))
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop XXSmall'>")
            Response.Write("<input type='text' id='txtPalletPackQuantity' name='txtPalletPackQuantity' value='" & Format(dblValue, "##0") & "' " & IIf(intMode > 0, " onchange='checkNumeric(this,0)' ", "") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='276' />")
            If Trim(dtEDIHdr.Rows(0).Item("PalletPackQuantity")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PalletPackQuantity")) & "&nbsp;</span>")
            If dtSRHdr.Rows.Count > 0 Then
                If dtSRHdr.Rows(0).Item("PalletQty") > 0 Then Response.Write("<br /><span class='Green'>&nbsp;" & Format(dtSRHdr.Rows(0).Item("PalletQty"), "##0") & "</span>")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------------------------

            ' ----------- Loadability --------------------------------------------------------
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='top' width='1%' class='BorderLeft BorderTop BorderRightSilver'>&nbsp;</td>")
            ' --------------------------------------------------------------------------------

            Response.Write("</tr>")
            ' =================================================================================================================


            ' ----------- Gap ----------------------------------------------------------------
            Response.Write("<tr><td colspan='16' class=BorderTopSilver FourPX'>&nbsp;</td></tr>")
            ' --------------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
#End Region

#Region " Step 7 - Comments Details "
        Public Sub DisplayCommentDetails()
            If wzSRMapping.ActiveStepIndex <> 7 Then Exit Sub

            ' ----------- If No Comments -----------------------------------------------------
            If Trim(dtEDIHdr.Rows(0).Item("Comments")) = "" Then
                Response.Write("<br /><span class='ErrorMessage Bold'>&nbsp;NO Comments&nbsp;</span>")
                Exit Sub
            End If
            ' --------------------------------------------------------------------------------


            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' border='0'>")
            ' =========== Row Data ===========================================================
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap width='1%' valign='top' class='BorderTop BorderBottom questions'>&nbsp;&nbsp;</td>")
            ' -- Selection Option ---------------------------------------------------
            Response.Write("<td width='48%' valign='top' class='BorderTop BorderBottom questions'>")
            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' border='0'>")
            ' -- Add Option ---------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td width='2%' align='right' valign='middle' class='questions'>")
            Response.Write("&nbsp;<input type='radio' id='rdCommentAction' name='rdCommentAction' value='0' " _
                & IIf(dtEDIHdr.Rows(0).Item("CommentAction") = 0, " checked ", "") & " " _
                & IIf(intMode > 0, " onclick='SetCommentAction(0)' ", " disabled ") & " />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='98%' align='left' valign='middle' class='questions'>")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetCommentAction(0)'", "") & " />Add Comments</a>&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -- Skip Option --------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td width='2%' align='right' valign='middle' class='questions'>")
            Response.Write("&nbsp;<input type='radio' id='rdCommentAction' name='rdCommentAction' value='-1' " _
                & IIf(dtEDIHdr.Rows(0).Item("CommentAction") < 0, " checked ", "") & " " _
                & IIf(intMode > 0, " onclick='SetCommentAction(1)' ", " disabled ") & " />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='98%' align='left' valign='middle' class='questions'>")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetCommentAction(1)'", "") & " />Skip Comments</a>&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Update Option ------------------
            DisplaySRComments()
            Response.Write("</table>")
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            Response.Write("<td nowrap width='1%' valign='top' class='BorderTop BorderRight BorderBottom questions'>&nbsp;&nbsp;</td>")
            ' -- Comments -----------------------------------------------------------
            Response.Write("<td width='48%' valign='top' class='BorderTop BorderBottom questions'>")
            Response.Write("<textarea id='taComments' name='taComments' rows='3' class='InputBorder questions' " _
                & " style='width:100%; " & IIf(dtEDIHdr.Rows(0).Item("CommentAction") < 0, "display:none", "") & "' " & IIf(intMode > 0, "", " readOnly ") & ">")
            Response.Write("" & IIf(Trim(dtEDIHdr.Rows(0).Item("MasterComments")) <> "", Trim(dtEDIHdr.Rows(0).Item("MasterComments")), Trim(dtEDIHdr.Rows(0).Item("Comments"))) & "</textarea>")
            Response.Write("<span class='silver Bold'>" & dtEDIHdr.Rows(0).Item("Comments") & "</span>")
            Response.Write("<input type='hidden' id='hdCommentAction' name='hdCommentAction' value='" & dtEDIHdr.Rows(0).Item("CommentAction") & "' />")
            Response.Write("<input type='hidden' id='hdSRCriticalRowID' name='hdSRCriticalRowID' value='" & Trim(dtEDIHdr.Rows(0).Item("SRCriticalRowID")) & "' />")
            Response.Write("</td>")
            ' -----------------------------------------------------------------------
            Response.Write("<td nowrap width='1%' valign='top' class='BorderTop BorderRight BorderBottom questions'>&nbsp;&nbsp;</td>")
            Response.Write("</tr>")
            ' ================================================================================


            Response.Write("</table>")
        End Sub
        Private Sub DisplaySRComments()
            If dtSRHdr.Rows.Count < 1 Then Exit Sub
            If Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "" Then Exit Sub

            Dim intLoop As Integer
            Dim dtCom As DataTable

            ' -- Load Critical Detials ------------------------------------------------
            strQry = " Select pRowID, DefectDescr From SampleRqstCritical " & _
                " Where SRID = '" & Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) & "' " & _
                " Order by pRowID "
            dtCom = CommonFxn.GetData(strQry).Tables(0)
            If dtCom.Rows.Count < 1 Then Exit Sub
            ' -------------------------------------------------------------------------

            ' -- Put Update Radio Option ----------------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td width='2%' align='right' valign='middle' class='questions'>")
            Response.Write("&nbsp;<input type='radio' id='rdCommentAction' name='rdCommentAction' value='1' " _
                & IIf(dtEDIHdr.Rows(0).Item("CommentAction") > 0, " checked ", "") & " " _
                & IIf(intMode > 0, " onclick='SetCommentAction(2)' ", " disabled ") & " />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='98%' align='left' valign='middle' class='questions'>")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetCommentAction(2)'", "") & " />Update Comments</a>&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------------

            ' =========== Show SR Comments ===================================================
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td width='2%' align='right' valign='middle' class='questions'>&nbsp;</td>")
            Response.Write("<td nowrap width='98%' align='left' valign='top' class='questions'>")
            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' border='0'>")
            ' -- Show Data ------------------------------------------------------------
            For intLoop = 0 To dtCom.Rows.Count - 1

                Response.Write("<tr style='height: 20px'>")
                Response.Write("<td width='1%' align='left' valign='middle' class='questions'>")
                Response.Write("<input type='radio' id='rdSRCriticalRowID' name='rdSRCriticalRowID' " _
                    & " value='" & Trim(dtCom.Rows(intLoop).Item("pRowID")) & "' " _
                    & IIf(Trim(dtEDIHdr.Rows(0).Item("SRCriticalRowID")) = Trim(dtCom.Rows(intLoop).Item("pRowID")), " checked ", "") & " " _
                    & IIf(intMode > 0, " onclick='SetRadioValueEx(document.Form1.rdSRCriticalRowID, document.Form1.hdSRCriticalRowID, " & intLoop & ")' ", " disabled ") & " " _
                    & " " & IIf(dtEDIHdr.Rows(0).Item("CommentAction") > 0, "", "style='display:none'") & " />")
                Response.Write("<span id='spnSRCriticalRowID' " & IIf(dtEDIHdr.Rows(0).Item("CommentAction") > 0, "style='display:none'", "") & ">" & Format(intLoop + 1, "0") & ".&nbsp;</span>")
                Response.Write("</td>")
                Response.Write("<td nowrap width='98%' align='left' valign='middle' class='questions'>")
                Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioValueEx(document.Form1.rdSRCriticalRowID, document.Form1.hdSRCriticalRowID, " & intLoop & ")'", "") & " />")
                Response.Write("" & Trim(dtCom.Rows(intLoop).Item("DefectDescr")) & "</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")

            Next
            ' -------------------------------------------------------------------------
            Response.Write("</table></td></tr>")
            ' ================================================================================

        End Sub
#End Region

#Region " Step 8 - Finish Details "
        Public Sub DisplayFinishDetails()
            If wzSRMapping.ActiveStepIndex <> 8 Then Exit Sub
            Dim strValue As String

            ' =========== Processed or Skipped ===============================================
            If Not IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) Or Not IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then

                strValue = IIf(Not IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")), "Processed", "Skipped")
                Response.Write("<tr style='height: 20px'>")
                Response.Write("<td nowrap colspan='6' width='100%' valign='top' class='GroupHead BorderLeft BorderRight BorderBottom SmallCaps'>")
                Response.Write(strValue & "&nbsp;</td>")
                Response.Write("</tr>")

                strValue &= " EDI details for " & strSRCaption & " " _
                    & " on " & Format(IIf(Not IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")), dtEDIHdr.Rows(0).Item("recProcessDt"), dtEDIHdr.Rows(0).Item("recSkipDt")), "dd-MMM-yyyy") _
                    & " by " & Trim(dtEDIHdr.Rows(0).Item("recUserName"))
                Response.Write("<tr style='height: 20px'>")
                Response.Write("<td nowrap colspan='6' width='100%'  valign='top' class='BorderLeft BorderRight BorderBottom ErrorMessage Bold'>")
                Response.Write("&nbsp;&nbsp;&nbsp;" & strValue & "&nbsp;</td>")
                Response.Write("</tr>")
                Exit Sub
            End If
            ' ================================================================================

            ' =========== Caption ============================================================
            ' ----------- Caption ---------------------------------------------
            strValue = IIf(Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "", "Add A New", "Update Existing") & " " & strSRCaption
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap colspan='6' width='100%' valign='top' class='GroupHead BorderLeft BorderRight BorderBottom SmallCaps'>")
            Response.Write(strValue & "&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Review Message --------------------------------------
            Response.Write("<tr style='height: 20px'>")
            Response.Write("<td nowrap colspan='6' width='100%'  valign='top' class='BorderLeft BorderRight BorderBottom ErrorMessage Bold'>")
            Response.Write("&nbsp;&nbsp;&nbsp;Please review the MAPPING details before affecting the " & strSRCaption & "&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------
            ' ================================================================================

            ' =========== Item Ref ===========================================================
            'Response.Write("<tr style='height: 20px'>")
            'Response.Write("<td nowrap width='1%' valign='top' class='BorderLeft BorderRight BorderBottom questions'>&nbsp;Item&nbsp;</td>")
            'Response.Write("<td nowrap width='1%' valign='top' class='BorderRight BorderBottom questions Bold'>")
            'Response.Write(FrontObject.removeZeros(Trim(dtEDIHdr.Rows(0).Item("ItemNo")), 2) & "&nbsp;</td>")
            'Response.Write("</tr>")
            ' ================================================================================
        End Sub
#End Region

#End Region

#Region " Save Data "
        Private Function SaveEDIDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return True
            Dim blnDirty(7) As Boolean

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnDirty(0) = GetCustomerVendorDetails(intSaveStep)
            blnDirty(1) = GetItemDetails(intSaveStep)
            blnDirty(2) = GetTeamDetails(intSaveStep)
            blnDirty(3) = GetPriceDetails(intSaveStep)
            blnDirty(4) = GetColorDetails(intSaveStep)
            blnDirty(5) = GetPictureDetails(intSaveStep)
            blnDirty(6) = GetLogisticDetails(intSaveStep)
            blnDirty(7) = GetCommentDetails(intSaveStep)
            If Not blnDirty(0) And Not blnDirty(1) And Not blnDirty(2) And Not blnDirty(3) _
                And Not blnDirty(4) And Not blnDirty(5) And Not blnDirty(6) And Not blnDirty(7) Then Return True
            ' -------------------------------------------------------------------------

            ' -- Server-side Validation -----------------------------------------------
            '       - None -
            ' -------------------------------------------------------------------------

            ' == Save Data ==========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Return False
            End If

            ' -- Cusomter & Vendor Details --------------------------------------------
            If Not SaveCustomerVendorDetails(intSaveStep) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Customer & Vendor mapping.")
                Return False
            End If
            ' -------------------------------------------------------------------------

            ' -- Item Details ---------------------------------------------------------
            If Not SaveItemDetails(intSaveStep) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Item mapping.")
                Return False
            End If
            ' -------------------------------------------------------------------------

            ' -- Team Details ---------------------------------------------------------
            If Not SaveTeamDetails(intSaveStep) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Team mapping.")
                Return False
            End If
            ' -------------------------------------------------------------------------

            ' -- Price Details --------------------------------------------------------
            If Not SavePriceDetails(intSaveStep) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Price mapping.")
                Return False
            End If
            ' -------------------------------------------------------------------------

            ' -- Color Details --------------------------------------------------------
            If Not SaveColorDetails(intSaveStep) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Color mapping.")
                Return False
            End If
            ' -------------------------------------------------------------------------

            ' -- Picture Details ------------------------------------------------------
            If Not SavePictureDetails(intSaveStep) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Picture mapping.")
                Return False
            End If
            ' -------------------------------------------------------------------------

            ' -- Logistic Details -----------------------------------------------------
            If Not SaveLogisticDetails(intSaveStep) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Logistic mapping.")
                Return False
            End If
            ' -------------------------------------------------------------------------

            ' -- Comment Details ------------------------------------------------------
            If Not SaveCommentDetails(intSaveStep) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Comment mapping.")
                Return False
            End If
            ' -------------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            ' =======================================================================================
            ErrorCode2Msg("")

            ' -- Try to Map -----------------------------------------------------------
            EDIFxn.MapEDIData(Trim(dtEDIHdr.Rows(0).Item("EDIType")), strpRowID, "")
            ' -------------------------------------------------------------------------
            LoadDataTables()

            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Step 0 - Customer Vendor Details "
        Private Function SaveCustomerVendorDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return True
            If intSaveStep <> 0 Then Return True

            ' -- Save EDI Header ------------------------------------------------------
            strQry = " Update EDIImportFileDataSR0 Set " & _
                " CustomerID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                " VendorID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                " HasDepartment = " & IIf(dtEDIHdr.Rows(0).Item("HasDepartment") < 0, "Null", dtEDIHdr.Rows(0).Item("HasDepartment")) & ", " & _
                " DeptID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("DeptID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("DeptID") & "'") & ", " & _
                " BuyerID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                " SampleRequestID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("SampleRequestID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "", "CommentAction=null, SRCriticalRowID=null,", "") & " " & _
                " " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Private Function GetCustomerVendorDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return False
            If intSaveStep <> 0 Then Return False
            Dim blnDirty As Boolean

            ' -- Get Data -------------------------------------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "CustomerID", Trim(Request("hdCustomerID")), blnDirty)
            FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterCustomerName", Trim(Request("txtCustomer")), False)

            If blnDirty Then
                dtEDIHdr.Rows(0).Item("HasDepartment") = -1 : dtEDIHdr.Rows(0).Item("DeptID") = "" : dtEDIHdr.Rows(0).Item("BuyerID") = ""
            End If

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "VendorID", Trim(Request("hdVendorID")), blnDirty)
            FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterVendorName", Trim(Request("txtVendor")), False)
            ' -------------------------------------------------------------------------

            ' -- If Dirty, Get SR ID --------------------------------------------------
            If blnDirty Then dtEDIHdr.Rows(0).Item("SampleRequestID") = ""
            ' -------------------------------------------------------------------------

            Return blnDirty
        End Function
        'Private Sub VerifySampleRequestID()
        '    Dim strSRStatus As String = ""

        '    ' -- Verify, if Mapped -----------------------------------------------
        '    If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "" Or Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "" Or Trim(dtEDIHdr.Rows(0).Item("SRItemID")) = "" Then Exit Sub
        '    ' --------------------------------------------------------------------

        '    ' -- Get SR ID ------------------------------------------------------------
        '    dtEDIHdr.Rows(0).Item("SampleRequestID") = EDIFxn.GetSampleRequestID(dtEDIHdr.Rows(0).Item("CustomerID"), _
        '        dtEDIHdr.Rows(0).Item("VendorID"), dtEDIHdr.Rows(0).Item("SRItemID"))
        '    ' -------------------------------------------------------------------------
        'End Sub
#End Region

#Region " Step 1 - Item Details "
        Private Function SaveItemDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return True
            If intSaveStep <> 1 Then Return True

            ' -- Save EDI Header ------------------------------------------------------
            strQry = " Update EDIImportFileDataSR0 Set " & _
                " SRItemID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("SRItemID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("SRItemID") & "'") & ", " & _
                " HasColors = " & IIf(dtEDIHdr.Rows(0).Item("HasColors") < 0, "Null", dtEDIHdr.Rows(0).Item("HasColors")) & ", " & _
                " MasterClientItemCode = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterClientItemCode")), "'", "''") & "', " & _
                " MasterVendorItemCode = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterVendorItemCode")), "'", "''") & "', " & _
                " MasterHTS = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterHTS")), "'", "''") & "', " & _
                " MOQUnitsID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("MOQUnitsID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("MOQUnitsID") & "'") & ", " & _
                " BaseMaterialID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("BaseMaterialID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BaseMaterialID") & "'") & ", "
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) < 1 Then
                strQry &= " MasterComposition = '', CompositionID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("CompositionID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CompositionID") & "'") & ", "
            Else
                strQry &= " CompositionID = null, MasterComposition = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterCompositionName")), "'", "''") & "', "
            End If
            strQry &= " SampleRequestID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("SampleRequestID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "", "CommentAction=null, SRCriticalRowID=null,", "") & " " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Private Function GetItemDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return False
            If intSaveStep <> 1 Then Return False

            Dim blnDirty As Boolean

            ' -- Get Data -------------------------------------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "SRItemID", Trim(Request("hdItemID")), blnDirty)
            FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ItemRef", Trim(Request("hdItemRef")), False)
            FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterItemDescr", Trim(Request("hdItemDs")), False)
            ' -------------------------------------------------------------------------

            ' -- If Dirty, Get SR ID --------------------------------------------------
            If blnDirty Then
                dtEDIHdr.Rows(0).Item("SampleRequestID") = ""
                dtEDIHdr.Rows(0).Item("HasColors") = -1
            End If
            ' -------------------------------------------------------------------------

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterClientItemCode", Trim(Request("txtClientItemCode")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterVendorItemCode", Trim(Request("txtVendorItemCode")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterHTS", Trim(Request("txtHTS")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MOQUnitsID", Trim(Request("cboMOQUnits")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "BaseMaterialID", Trim(Request("hdBaseMaterialID")), blnDirty)
            FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterBaseMaterialName", Trim(Request("txtBaseMaterial")), False)

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) < 1 Then
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "CompositionID", Trim(Request("hdCompositionID")), blnDirty)
                FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterCompositionName", Trim(Request("txtComposition")), False)
            Else
                dtEDIHdr.Rows(0).Item("CompositionID") = ""
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterCompositionName", Trim(Request("txtComposition")), blnDirty)
            End If

            Return blnDirty
        End Function
#End Region

#Region " Step 2 - Team Details "
        Private Function SaveTeamDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return True
            If intSaveStep <> 2 Then Return True

            ' -- Save EDI Header ------------------------------------------------------
            strQry = " Update EDIImportFileDataSR0 Set " & _
                " MRID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("MRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("MRID") & "'") & ", " & _
                " TeamID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("TeamID") & "'") & ", " & _
                " QRID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("QRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QRID") & "'") & ", " & _
                " LRID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("LRID") & "'") & ", " & _
                " QPAID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("QPAID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QPAID") & "'") & ", " & _
                " DeptID = " & IIf(dtEDIHdr.Rows(0).Item("HasDepartment") > 0 And Trim(dtEDIHdr.Rows(0).Item("DeptID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("DeptID") & "'") & ", " & _
                " BuyerID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                " SeasonID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Private Function GetTeamDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return False
            If intSaveStep <> 2 Then Return False

            Dim blnDirty As Boolean

            ' -- Get Data -------------------------------------------------------------
            If Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "" Then
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MRID", Trim(Request("cboMR")), blnDirty, "C")
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "TeamID", Trim(Request("cboTeam")), blnDirty, "C")
                If dtEDIHdr.Rows(0).Item("HasDepartment") > 0 Then blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "DeptID", Trim(Request("cboDept")), blnDirty, "C")
            End If
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "QRID", Trim(Request("cboQR")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "LRID", Trim(Request("cboLR")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "QPAID", Trim(Request("cboQPA")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "BuyerID", Trim(Request("cboBuyer")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "SeasonID", Trim(Request("cboSeason")), blnDirty, "C")
            ' -------------------------------------------------------------------------

            Return blnDirty
        End Function
#End Region

#Region " Step 3 - Price Details "
        Private Function SavePriceDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return True
            If intSaveStep <> 3 Then Return True

            ' -- Save EDI Header ------------------------------------------------------
            strQry = " Update EDIImportFileDataSR0 Set " & _
                " MasterPrice = " & Val(dtEDIHdr.Rows(0).Item("MasterPrice")) & ", " & _
                " MasterMOQ = " & Val(dtEDIHdr.Rows(0).Item("MasterMOQ")) & ", " & _
                " CurrencyID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                " FOBPtID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Private Function GetPriceDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return False
            If intSaveStep <> 3 Then Return False

            Dim blnDirty As Boolean

            ' -- Get Data -------------------------------------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPrice", Val(Request("txtPrice")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterMOQ", Val(Request("txtMOQ")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "CurrencyID", Trim(Request("cboCurrency")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "PriceTermID", Trim(Request("cboPriceTerm")), blnDirty, "C")
            ' -------------------------------------------------------------------------

            Return blnDirty
        End Function
#End Region

#Region " Step 4 - Color Details "
        Private Function SaveColorDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return True
            If intSaveStep <> 4 Then Return True

            Dim intLoop As Integer

            ' -- Save EDI Detail ------------------------------------------------------
            For intLoop = 0 To dtEDIDtl.Rows.Count - 1
                If dtEDIDtl.Rows(intLoop).Item("recDirty") > 0 Then
                    strQry = " Update EDIImportFileDataSR1 Set " & _
                        " ColorID = " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "'") & ", " & _
                        " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("pRowID")) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Private Function GetColorDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return False
            If intSaveStep <> 4 Then Return False

            Dim blnDirty As Boolean
            Dim intLoop As Integer
            Dim arrEDIDtlID(), arrColorID(), arrColorDs() As String
            Dim dr0() As DataRow

            ' -- Get Data -------------------------------------------------------------
            arrEDIDtlID = Request.Form.GetValues("hdEDIDtlRowID")
            arrColorID = Request.Form.GetValues("hdSRColorID")
            arrColorDs = Request.Form.GetValues("txtSRColorDescr")
            If IsNothing(arrEDIDtlID) Then Return True
            ' -------------------------------------------------------------------------

            ' -- Set Data -------------------------------------------------------------
            For intLoop = 0 To arrEDIDtlID.Length - 1
                dr0 = dtEDIDtl.Select("pRowID = '" & Trim(arrEDIDtlID(intLoop)) & "' ")
                If dr0.Length > 0 Then
                    If Trim(dr0(0).Item("ColorID")) <> Trim(arrColorID(intLoop)) Then
                        dr0(0).Item("ColorID") = Trim(arrColorID(intLoop))
                        dr0(0).Item("MasterColorDescr") = Trim(arrColorDs(intLoop))
                        dr0(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next
            ' -------------------------------------------------------------------------
            Return blnDirty
        End Function
#End Region

#Region " Step 5 - Picture Details "
        Private Function SavePictureDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return True
            If intSaveStep <> 5 Then Return True

            ' -- Save EDI Header ------------------------------------------------------
            strQry = " Update EDIImportFileDataSR0 Set " & _
                " ProductPictureAction = " & Val(dtEDIHdr.Rows(0).Item("ProductPictureAction")) & ", " & _
                " ProductPictureID = " & IIf(Val(dtEDIHdr.Rows(0).Item("ProductPictureAction")) <= 0 Or Trim(dtEDIHdr.Rows(0).Item("ProductPictureID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ProductPictureID") & "'") & ", " & _
                " ProductPicture2Action = " & Val(dtEDIHdr.Rows(0).Item("ProductPicture2Action")) & ", " & _
                " ProductPicture2ID = " & IIf(Val(dtEDIHdr.Rows(0).Item("ProductPicture2Action")) <= 0 Or Trim(dtEDIHdr.Rows(0).Item("ProductPicture2ID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ProductPicture2ID") & "'") & ", " & _
                " ProductPicture3Action = " & Val(dtEDIHdr.Rows(0).Item("ProductPicture3Action")) & ", " & _
                " ProductPicture3ID = " & IIf(Val(dtEDIHdr.Rows(0).Item("ProductPicture3Action")) <= 0 Or Trim(dtEDIHdr.Rows(0).Item("ProductPicture3ID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ProductPicture3ID") & "'") & ", " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Private Function GetPictureDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return False
            If intSaveStep <> 5 Then Return False

            Dim blnDirty As Boolean

            ' -- Get Data -------------------------------------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ProductPictureAction", Val(Request("hdProductPictureAction")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ProductPictureID", Trim(Request("hdProductPictureID")), blnDirty, "C")

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ProductPicture2Action", Val(Request("hdProductPicture2Action")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ProductPicture2ID", Trim(Request("hdProductPicture2ID")), blnDirty, "C")

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ProductPicture3Action", Val(Request("hdProductPicture3Action")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ProductPicture3ID", Trim(Request("hdProductPicture3ID")), blnDirty, "C")
            ' -------------------------------------------------------------------------

            If dtEDIHdr.Rows(0).Item("ProductPictureAction") > 0 And Trim(dtEDIHdr.Rows(0).Item("ProductPictureID")) = "" Then
                dtEDIHdr.Rows(0).Item("ProductPictureAction") = 0
            End If
            If dtEDIHdr.Rows(0).Item("ProductPicture2Action") > 0 And Trim(dtEDIHdr.Rows(0).Item("ProductPicture2ID")) = "" Then
                dtEDIHdr.Rows(0).Item("ProductPicture2Action") = 0
            End If
            If dtEDIHdr.Rows(0).Item("ProductPicture3Action") > 0 And Trim(dtEDIHdr.Rows(0).Item("ProductPicture3ID")) = "" Then
                dtEDIHdr.Rows(0).Item("ProductPicture3Action") = 0
            End If

            Return blnDirty
        End Function
#End Region

#Region " Step 6 - Logistic Details "
        Private Function SaveLogisticDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return True
            If intSaveStep <> 6 Then Return True

            ' -- Save EDI Header ------------------------------------------------------
            strQry = " Update EDIImportFileDataSR0 Set " & _
                " MeasurementUnitID = " & Val(dtEDIHdr.Rows(0).Item("MeasurementUnitID")) & ", " & _
                " WeightUnitID = " & Val(dtEDIHdr.Rows(0).Item("WeightUnitID")) & ", " & _
                " " & _
                " MasterProductPackDescription = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterProductPackDescription")), "'", "''") & "', " & _
                " MasterProductLength = " & Val(dtEDIHdr.Rows(0).Item("MasterProductLength")) & ", " & _
                " MasterProductWidth = " & Val(dtEDIHdr.Rows(0).Item("MasterProductWidth")) & ", " & _
                " MasterProductHeight = " & Val(dtEDIHdr.Rows(0).Item("MasterProductHeight")) & ", " & _
                " MasterProductBarCodeType = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterProductBarCodeType")), "'", "''") & "', " & _
                " MasterProductBarCode = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterProductBarCode")), "'", "''") & "', " & _
                " MasterProductWeight = " & Val(dtEDIHdr.Rows(0).Item("MasterProductWeight")) & ", " & _
                " MasterProductVolume = " & Val(dtEDIHdr.Rows(0).Item("MasterProductVolume")) & ", " & _
                " " & _
                " MasterInnerPackDescription = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackDescription")), "'", "''") & "', " & _
                " MasterInnerPackingLength = " & Val(dtEDIHdr.Rows(0).Item("MasterInnerPackingLength")) & ", " & _
                " MasterInnerPackingWidth = " & Val(dtEDIHdr.Rows(0).Item("MasterInnerPackingWidth")) & ", " & _
                " MasterInnerPackingHeight = " & Val(dtEDIHdr.Rows(0).Item("MasterInnerPackingHeight")) & ", " & _
                " MasterInnerPackBarCodeType = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackBarCodeType")), "'", "''") & "', " & _
                " MasterInnerPackBarCode = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackBarCode")), "'", "''") & "', " & _
                " MasterInnerPackingGrossWeight = " & Val(dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossWeight")) & ", " & _
                " MasterInnerPackingGrossVolume = " & Val(dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossVolume")) & ", " & _
                " MasterInnerPackQuantity = " & Val(dtEDIHdr.Rows(0).Item("MasterInnerPackQuantity")) & ", " & _
                " " & _
                " MasterMasterPackDescription = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackDescription")), "'", "''") & "', " & _
                " MasterMasterPackingLength = " & Val(dtEDIHdr.Rows(0).Item("MasterMasterPackingLength")) & ", " & _
                " MasterMasterPackingWidth = " & Val(dtEDIHdr.Rows(0).Item("MasterMasterPackingWidth")) & ", " & _
                " MasterMasterPackingHeight = " & Val(dtEDIHdr.Rows(0).Item("MasterMasterPackingHeight")) & ", " & _
                " MasterMasterPackBarCodeType = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackBarCodeType")), "'", "''") & "', " & _
                " MasterMasterPackBarCode = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackBarCode")), "'", "''") & "', " & _
                " MasterMasterPackingGrossWeight = " & Val(dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossWeight")) & ", " & _
                " MasterMasterPackingGrossVolume = " & Val(dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossVolume")) & ", " & _
                " MasterMasterPackQuantity = " & Val(dtEDIHdr.Rows(0).Item("MasterMasterPackQuantity")) & ", " & _
                " " & _
                " MasterPalletPackDescription = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackDescription")), "'", "''") & "', " & _
                " MasterPalletPackingLength = " & Val(dtEDIHdr.Rows(0).Item("MasterPalletPackingLength")) & ", " & _
                " MasterPalletPackingWidth = " & Val(dtEDIHdr.Rows(0).Item("MasterPalletPackingWidth")) & ", " & _
                " MasterPalletPackingHeight = " & Val(dtEDIHdr.Rows(0).Item("MasterPalletPackingHeight")) & ", " & _
                " MasterPalletBarCodeType = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterPalletBarCodeType")), "'", "''") & "', " & _
                " MasterPalletPackBarCode = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackBarCode")), "'", "''") & "', " & _
                " MasterPalletPackingGrossWeight = " & Val(dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossWeight")) & ", " & _
                " MasterPalletPackingGrossVolume = " & Val(dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossVolume")) & ", " & _
                " MasterPalletPackQuantity = " & Val(dtEDIHdr.Rows(0).Item("MasterPalletPackQuantity")) & ", " & _
                " " & _
                " MasterUnitsPer20 = " & Val(dtEDIHdr.Rows(0).Item("MasterUnitsPer20")) & ", " & _
                " MasterUnitsPer40 = " & Val(dtEDIHdr.Rows(0).Item("MasterUnitsPer40")) & ", " & _
                " MasterUnitsPer40HC = " & Val(dtEDIHdr.Rows(0).Item("MasterUnitsPer40HC")) & ", " & _
                " MasterUnitsPer45 = " & Val(dtEDIHdr.Rows(0).Item("MasterUnitsPer45")) & ", " & _
                " " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Private Function GetLogisticDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return False
            If intSaveStep <> 6 Then Return False

            Dim blnDirty As Boolean

            ' -- Get Data -------------------------------------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MeasurementUnitID", Math.Max(0, Val(Request("hdMeasurementUnit"))), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "WeightUnitID", Math.Max(0, Val(Request("hdWeightUnit"))), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterProductPackDescription", Trim(Request("txtProductPackDescription")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterProductLength", Val(Request("txtProductLength")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterProductWidth", Val(Request("txtProductWidth")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterProductHeight", Val(Request("txtProductHeight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterProductBarCodeType", Trim(Request("txtProductBarCodeType")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterProductBarCode", Trim(Request("txtProductBarCode")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterProductWeight", Val(Request("txtProductWeight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterProductVolume", Val(Request("txtProductVolume")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterUnitsPer20", Val(Request("txtUnitsPer20")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterUnitsPer40", Val(Request("txtUnitsPer40")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterUnitsPer40HC", Val(Request("txtUnitsPer40HC")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterUnitsPer45", Val(Request("txtUnitsPer45")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterInnerPackDescription", Trim(Request("txtInnerPackDescription")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterInnerPackingLength", Val(Request("txtInnerPackingLength")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterInnerPackingWidth", Val(Request("txtInnerPackingWidth")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterInnerPackingHeight", Val(Request("txtInnerPackingHeight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterInnerPackBarCodeType", Trim(Request("txtInnerPackBarCodeType")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterInnerPackBarCode", Trim(Request("txtInnerPackBarCode")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterInnerPackingGrossWeight", Val(Request("txtInnerPackingGrossWeight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterInnerPackingGrossVolume", Val(Request("txtInnerPackingGrossVolume")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterInnerPackQuantity", Val(Request("txtInnerPackQuantity")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterMasterPackDescription", Trim(Request("txtMasterPackDescription")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterMasterPackingLength", Val(Request("txtMasterPackingLength")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterMasterPackingWidth", Val(Request("txtMasterPackingWidth")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterMasterPackingHeight", Val(Request("txtMasterPackingHeight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterMasterPackBarCodeType", Trim(Request("txtMasterPackBarCodeType")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterMasterPackBarCode", Trim(Request("txtMasterPackBarCode")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterMasterPackingGrossWeight", Val(Request("txtMasterPackingGrossWeight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterMasterPackingGrossVolume", Val(Request("txtMasterPackingGrossVolume")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterMasterPackQuantity", Val(Request("txtMasterPackQuantity")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPalletPackDescription", Trim(Request("txtPalletPackDescription")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPalletPackingLength", Val(Request("txtPalletPackingLength")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPalletPackingWidth", Val(Request("txtPalletPackingWidth")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPalletPackingHeight", Val(Request("txtPalletPackingHeight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPalletBarCodeType", Trim(Request("txtPalletBarCodeType")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPalletPackBarCode", Trim(Request("txtPalletPackBarCode")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPalletPackingGrossWeight", Val(Request("txtPalletPackingGrossWeight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPalletPackingGrossVolume", Val(Request("txtPalletPackingGrossVolume")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPalletPackQuantity", Val(Request("txtPalletPackQuantity")), blnDirty)
            ' -------------------------------------------------------------------------

            Return blnDirty
        End Function
#End Region

#Region " Step 7 - Comments Details "
        Private Function SaveCommentDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return True
            If intSaveStep <> 7 Then Return True

            ' -- Save EDI Header ------------------------------------------------------
            strQry = " Update EDIImportFileDataSR0 Set " & _
                " CommentAction = " & Val(dtEDIHdr.Rows(0).Item("CommentAction")) & ", " & _
                " SRCriticalRowID = " & IIf(Val(dtEDIHdr.Rows(0).Item("CommentAction")) <= 0 Or Trim(dtEDIHdr.Rows(0).Item("SRCriticalRowID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("SRCriticalRowID") & "'") & ", " & _
                " MasterComments = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterComments")), "'", "''") & "', " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Private Function GetCommentDetails(ByVal intSaveStep As Integer) As Boolean
            If intMode <= 0 Then Return False
            If intSaveStep <> 7 Then Return False

            Dim blnDirty As Boolean

            ' -- Get Data -------------------------------------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "CommentAction", Val(Request("hdCommentAction")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "SRCriticalRowID", Trim(Request("hdSRCriticalRowID")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterComments", Trim(Request("taComments")), blnDirty, "C")
            ' -------------------------------------------------------------------------

            Return blnDirty
        End Function
#End Region

#End Region

#Region " Process - Update Sample Request "
        Protected Sub wzSRMapping_FinishButtonClick(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.WizardNavigationEventArgs) Handles wzSRMapping.FinishButtonClick

            If Not blnCanProcess Then Exit Sub

            Dim EDIProc As New EDIUpdatePO(CommonFxn, strOptionID)
            ' ----- Process EDI Data ---------------------------------------------
            If Not EDIProc.ProcessEDIData(dtEDIHdr.Rows(0).Item("EDIType"), strpRowID, "") Then
                ErrorCode2Msg(EDIProc.ErrorMessage)
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            LoadDataTables()
            intCloseMe = 0 : intRefresh = 1
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SREDIEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SREDIENTRY', SREDIEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class


End Namespace
