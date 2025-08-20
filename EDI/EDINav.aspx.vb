Namespace BuyerEaseBH

    Partial Class EDINav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl As DataTable
        Public objEdiMrp As EDIMRPImport
        Public strOptionID, strStyleID, strParamString, strParamText, arrParamString(), strfilePath As String
        Public strRemoveStatus, strCboValue As String
        Public strEDIType, strEDITypeDs, strProfileID, strProfileDs, strProfileFileType, strProfileFileExtn, sEDIFileLogID, strFileLogID, strProcessOn As String
        Public intDtFormat, intOpenMode, iEDIStatus, iWorkType As Integer
        Public intPageSize, intSelectedPage, intTotalPages, intSaveSucess As Integer
        Public blnSR_Spiral, blnSR, blnMrp, blnMrpUpload As Boolean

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Dim intLoop As Integer
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            objEdiMrp = New EDIMRPImport(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))
            strEDIType = Trim(Request("EDIType"))
            strProfileID = Trim(Request("ProfileID"))
            sEDIFileLogID = Trim(Request("EDIFileLogID"))
            iEDIStatus = Val(Request("EDIStatus"))
            strParamString = Trim(Request("ParamInfo"))
            strProcessOn = ""

            If Trim(CommonFxn.GetCaptionValue(44, "")) <> "" And CommonFxn.GetOption("301073") Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/EDIX/EDINavX.aspx?OptionID=301073000")
                Exit Sub
            End If

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            ' -- Advance Search String -------------------------------------
            strStyleID = Trim(Request("hdStyleID"))
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' --------------------------------------------------------------
            blnMrp = CommonFxn.GetOption("306092000")
            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------
            If Not Page.IsPostBack Then
                If Not FillEDIType() Then Response.Redirect(CommonFxn.GErrorPage)
                If Trim(strEDIType) <> "" Then cboEDIType.SelectedValue = Trim(strEDIType)
                cboEDIType_SelectedIndexChanged(sender, e)
            End If
            FillData()
            Dim transType As String
            If cboEDIType.SelectedValue = "PO" Then
                transType = "PO No."
            ElseIf cboEDIType.SelectedValue = "CO" Then
                transType = "Expeditor DSR File"
            ElseIf cboEDIType.SelectedValue = "MR" Then
                transType = "MRP"
            ElseIf cboEDIType.SelectedValue = "VS" Then
                transType = "DSR"
            Else
                transType = "Sample Request"
            End If

            blnSR_Spiral = (Trim(cboProfile.SelectedValue) = "DEL0000015")
            blnSR = (Trim(cboEDIType.SelectedValue).ToUpper() = "SR")

            btnRemove.Attributes.Add("onclick", "return BulkAction('DELETE', '" & btnRemove.ClientID & "', '" & transType & "')")
            btnMap.Attributes.Add("onclick", "return BulkAction('MAP', '" & btnMap.ClientID & "', '" & transType & "')")
            btnProcess.Attributes.Add("onclick", "return BulkAction('PROCESS', '" & btnProcess.ClientID & "', '" & transType & "')")
            btnSkip.Attributes.Add("onclick", "return BulkAction('SKIP', '" & btnSkip.ClientID & "', '" & transType & "')")
            btnRework.Attributes.Add("onclick", "return BulkAction('REWORK', '" & btnRework.ClientID & "', '" & transType & "')")

            btnAutoMap.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to AUTO MAP " & transType & " ?')")
            btnAutoProcess.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to AUTO PROCESS " & transType & " ?')")
            ErrorCode2Msg()
            Me.Title = "Electronic Data Interchange"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function FillEDIType() As Boolean
            Dim strQry As String

            ' ---- Fill Profile for the EDI Type selected -------------------------------
            strQry = " Select sys.MainID, sys.MainDescr " & _
                " From sysData22 sys " & _
                " Where sys.GenID = '61' " & _
                "       And sys.MainID in (Select p.EDIType From EDIProfileHdr p " & _
                "                       Where p.recEnable = 1 And p.EDIType = sys.MainID) "
            'If blnMrp Then
            '    strQry &= " Union Select sys.MainID, sys.MainDescr " & _
            '            " From sysData22 sys  Where sys.GenID = '61'  And sys.MainID ='MR'"
            'End If
            strQry &= " Order by sys.MainDescr "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count < 1 Then Return False
            ' ---------------------------------------------------------------------------
            FrontObject.FillDropDown(cboEDIType, Dataset.Tables(0))
            cboEDIType.Visible = cboEDIType.Items.Count > 1
            Return True
        End Function
        Private Sub cboEDIType_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboEDIType.SelectedIndexChanged
            Dim strQry As String

            Session("SelIndex") = cboProfile.SelectedIndex
            ' ---- Fill Profile for the EDI Type selected -------------------------------
            strQry = " Select pRowID, ProfileName " & _
                " From EDIProfileHdr " & _
                " Where recEnable = 1 And EDIType = '" & cboEDIType.SelectedValue & "' " & _
                " Order by ProfileName "
            Dataset = CommonFxn.GetData(strQry)
            FrontObject.FillDropDown(cboProfile, Dataset.Tables(0))
            ' ---------------------------------------------------------------------------

            'If cboEDIType.SelectedValue = "SR" Then : ScriptManager.RegisterStartupScript(Me, GetType(Page), "OnSRChoose", "javascript:SetAttributeByID('btnList', 'btn', 'display', 'none');", True)
            'Else : ScriptManager.RegisterStartupScript(Me, GetType(Page), "OnSRChoose", "javascript:SetAttributeByID('btnList', 'btn', 'display', '');", True) : End If
            If Not Page.IsPostBack AndAlso Trim(strProfileID) <> "" Then cboProfile.SelectedValue = Trim(strProfileID)
            cboProfile.Visible = cboProfile.Items.Count > 1
            If cboProfile.Visible Then
                cboProfile_SelectedIndexChanged(sender, e)
            End If
        End Sub
        Private Sub cboProfile_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboProfile.SelectedIndexChanged, btnSearchGo.ServerClick
            ' intSelectedPage = 0
            If Page.IsPostBack Then cboProfile.SelectedIndex = Val(Session("SelIndex"))
        End Sub

#End Region

#Region " Fill Data "
        Public Sub FillData(Optional ByVal strList As String = "")
            dtDtl = Nothing
            cboEDIType_SelectedIndexChanged(cboEDIType, New EventArgs())

            Select Case cboEDIType.SelectedValue
                Case "PO"
                    FillDataPO(strList)

                Case "SR"
                    FillDataSR(strList)
                Case "CO"
                    FillDataCO(strList)
                Case "MR"
                    FillDataMRP(strList)
                Case "VS"
                    FillDataDSR(strList)
                Case Else
            End Select
            If IsNothing(dtDtl) Then Exit Sub

            If dtDtl.Columns.Contains("WORKTYPE") AndAlso dtDtl.Rows.Count > 0 Then
                Me.iWorkType = Val(dtDtl.Rows(0)("WorkType"))
            Else
                Me.iWorkType = 0
            End If

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtDtl.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Sub
        Public Sub FillGrid()
            btnRework.Visible = False
            btnRemove.Visible = False
            btnMap.Visible = False
            btnProcess.Visible = False
            btnSkip.Visible = False
            btnAutoMap.Visible = False
            btnAutoProcess.Visible = False

            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Select Case cboEDIType.SelectedValue
                Case "PO"
                    FillGridPO()

                Case "SR"
                    FillGridSR()
                Case "CO"
                    FillGridCO()
                Case "MR"
                    FillGridMRP()
                Case "VS"
                    FillGridDSR()
                Case Else
            End Select

        End Sub
#End Region

#Region " Purchase Order Navigation "
        Private Sub FillDataPO(Optional ByVal strList As String = "")
            Dim strSql, strValue As String

            ' ----- Load Data -----------------------------------------------------------
            strSql = " Select d0.pRowID As EDIpRowID, IsNull(d0.BuyerPOID, '') As BuyerPOID, d0.IsMapped, d0.MappingString, " & _
                " ISNull(d0.BuyerPONo,'') As BuyerPONo, " & _
                " d0.BuyerPODt, d0.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " DeptName = (Case When gdDept.MainDescr is null Then ISNULL(d0.DeptName,'') Else gdDept.MainDescr End),  " & _
                " VendorName = (Case When Vend.DisplayName is null Then ISNULL(d0.VendorName,'') Else Vend.DisplayName End),  " & _
                " VendorContact = (Case When Mer.DisplayName is null Then ISNULL(d0.VendorContactName,'') Else Mer.DisplayName End),  " & _
                " BuyerName = (Case When AssoBuy.DisplayName is null Then ISNULL(d0.BuyerName,'') Else AssoBuy.DisplayName End),  " & _
                " ISNull(d0.CurrencyName,'') As CurrencyName, IsNull(d0.POLevelName,'')As POLevelName, " & _
                " IsNull(d0.StatusName,'') As StatusName, ISNull(d0.ShipmentTermsName,'') As ShipmentTermsName, ISNull(d0.PayTermName,'') As PayTermName, " & _
                " ISNull(d0.DeptID,'') As DeptID, ISNull(d0.VendorID,'') As VendorID, ISNull(d0.VendorContactID,'') As VendorContactID, " & _
                " ISNull(d0.BuyerID,'') As BuyerID, ISNull(d0.CurrencyID,'') As CurrencyID, ISNull(d0.POLevelID,'') As POLevelID, " & _
                " ISNull(d0.Status,'') As Status, ISNull(d0.ShipmentTermsID,'') As ShipmentTermsID, ISNull(d0.PayTermID,'') As PayTermID, " & _
                " ISNULL(d0.TeamID, '') as TeamID, TeamName = (Case When umMR.UserName is null Then ISNULL(d0.TeamName,'') Else Team.TeamDescr End),  " & _
                " ISNULL(d0.MRID, '') as MRID, MR = (Case When umMR.UserName is null Then ISNULL(d0.MRName,'') Else umMR.UserName End),  " & _
                " MRName = ISNULL((Select Distinct Top 1 sh.UserName " & _
                "               From TeamAssociate ta " & _
                "               Inner join SubTeamHeader sh on sh.pRowID = ta.SubTeamID " & _
                "               Where ta.AssoID = Cust.pRowID And ISNULL(ta.DeptID,'') = ISNULL(d0.DeptID,'') And sh.pRowID = ISNULL(d0.MRID,'')" & _
                "               Order by sh.UserName),''), " & _
                " MRName1 = ISNULL((Select Distinct Top 1 sh.UserName " & _
                "               From TeamAssociate ta " & _
                "               Inner join SubTeamHeader sh on sh.pRowID = ta.SubTeamID " & _
                "               Where ta.AssoID = Cust.pRowID And ISNULL(ta.DeptID,'') = ISNULL(d0.DeptID,'') " & _
                "               Order by sh.UserName),''), " & _
                " ISNULL(d0.QRID, '') as QRID, ISNULL(d0.QrName,'') as QR, " & _
                " ISNULL(d0.LRID, '') as LRID, ISNULL(d0.LRName,'') as LR, " & _
                " ISNULL(d0.QPAID, '') as QPAID, ISNULL(d0.QPAName,'') as QPA, " & _
                " ISNull(fl.EDIProfileID,'') As EDIProfileID, " & _
                " fl.pRowID as FileLogID, ISNull(fl.EDIFileName,'') As EDIFileName, fl.ImportDt, " & _
                " fl.EDIFileCreationDate, fl.EDIFileModificationDate, fl.EDIFileSize, fl.EDIFileExtn," & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(fl.EDIFileExtn)),'') As FileIcon, " & _
                " (Select Count(*) From EDIImportFileData0 pd0 " & _
                "       Inner Join EDIUploadFileLog pfl on pfl.pRowID = d0.EDIFileID " & _
                "       Where pfl.EDIProfileID = fl.EDIProfileID And pd0.BuyerPONo = d0.BuyerPONo  " & _
                "               And pd0.EDIFileID < d0.EDIFileID) As EarlierImportedCount, " & _
                " " & _
                " d0.recSkipDt, d0.recProcessDt, d0.recAddDt, d0.recDt, Isnull(pl.WORKTYPE,0) As WORKTYPE " & _
                " From EDIImportFileData0 d0 " & _
                " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
                " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = d0.CustomerID " & _
                " Inner Join sysData22 sys On sys.GenID = '61' And sys.MainID = pl.EDIType " & _
                " " & _
                " Left Join AssoHeader Vend On Vend.pRowID = d0.VendorID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = d0.BuyerID " & _
                " Left Join AssoContact Mer On Mer.pRowID = d0.VendorContactID " & _
                " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = d0.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
                " Left Join TeamHdr Team On Team.pRowID = d0.TeamID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = d0.MRID " & _
                " " & _
                " Where pl.EDIType = '" & cboEDIType.SelectedValue & "' And fl.EDIProfileID = '" & cboProfile.SelectedValue & "' "
                ' ---------------------------------------------------------------------------

                ' -- EDI FIle Log ID --------------------------------------------------------
            If Trim(sEDIFileLogID) <> "" Then strSql &= " And d0.EDIFileID = '" & Trim(sEDIFileLogID) & "' "
                ' ---------------------------------------------------------------------------
                ' -- Team wise Rights -------------------------------------------------------
            If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002") Then
                    ' Check for Team based on Mapped Customer
                strSql &= " And ( d0.CustomerID is null Or d0.CustomerID in " & _
                    "                   ( Select ta.AssoID From TeamAssociate ta" & _
                    "                       Inner join SubTeamDtl sd on sd.SubTeamHdrID = ta.SubTeamID " & _
                    "                       Where ta.AssoID = d0.CustomerID And sd.UserID = '" & CommonFxn.User.ID & "' " & _
                    "                   ) " & _
                    "           ) "

                    ' Check for Team based on Mapped Department
                strSql &= " And ( d0.DeptID is null Or d0.DeptID in " & _
                    "                  ( Select ta.DeptID From TeamAssociate ta" & _
                    "                       Inner join SubTeamDtl sd on sd.SubTeamHdrID = ta.SubTeamID " & _
                    "                       Where ta.AssoID = d0.CustomerID And ta.DeptID = d0.DeptID " & _
                    "                               And sd.UserID = '" & CommonFxn.User.ID & "' " & _
                    "                   ) " & _
                    "           ) "

                    ' Check for Team based on Mapped MR
                strSql &= " And ( d0.MRID is null Or d0.MRID in " & _
                    "                  ( Select sd.SubTeamHdrID From SubTeamDtl sd " & _
                    "                       Where sd.SubTeamHdrID = d0.MRID And sd.UserID = '" & CommonFxn.User.ID & "' " & _
                    "                   ) " & _
                    "           ) "
                End If
                ' ---------------------------------------------------------------------------

                ' -- Free Search ------------------------------------------------------------
            If Trim(txtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                strSql &= " And (d0.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.DeptName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.VendorName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.BuyerName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.CurrencyName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.ShipmentTermsName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.PayTermName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.POLevelName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.StatusName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
                End If
                ' ---------------------------------------------------------------------------

                ' == Advance Search ============================================================================
                ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                    Case 2, 98, 99           ' 2 - Buyer PO Date; 11 - Date of Import; 12 - Date of Process; 15 - Skip Date; 98 - Date of Modified
                        strValue = IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 15, "recSkipDt", IIf(Val(arrParamString(24)) = 12, "recProcessDt", IIf(Val(arrParamString(24)) = 11, "recAddDt", "BuyerPODt"))))
                        strSql &= " And D0." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, d0." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Period ----------------------------------------

                ' -- EDI Status ----------------------------------------
                If Page.IsPostBack OrElse iEDIStatus = 0 Then iEDIStatus = Val(arrParamString(26))
                Select Case iEDIStatus
                    Case 0                  ' 1 - Pending 
                        strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null "

                    Case 2                  ' 2 - Not Mapped
                        strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null And IsMapped = 0"

                    Case 3                  ' 3 - Mapped but Not Processed
                        strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null And IsMapped = 1"

                    Case 4                  ' 4 - Processed
                        strSql &= " And d0.recProcessDt is not null "

                    Case 15                  ' 4 - Skipped
                        strSql &= " And d0.recSkipDt is not null "
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- EDI Status ----------------------------------------

                '' -- PO Status ----------------------------------------
                Select Case Val(arrParamString(27))
                    Case 1                  ' 1- New Po's
                        strSql &= " And d0.BuyerPOID is null "

                    Case 2        ' 2 - Existing Po's
                        strSql &= " And d0.BuyerPOID is not null "

                    Case 50                     ' 65 - Item Cancelled
                        strSql &= " And d0.pRowID " & _
                            "   in (Select d1.EDIData0ID From EDIImportFileData1 d1 " & _
                            "           Where d1.EDIData0ID = d0.pRowID " & _
                            "               And d1.Status = '50' ) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - PO Status ----------------------------------

                ' -- Search ----------------------------------------------
                If Trim(arrParamString(46)) <> "" Then
                    strValue = Trim(arrParamString(46))
                    Select Case Val(arrParamString(30))
                        Case 11             ' 11 - PO
                            strSql &= " And (d0.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "   ) "
                        Case 12             ' 12 - Customer
                            strSql &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(d0.DeptName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "   ) "
                        Case 13             ' 13 - Vendor
                            strSql &= " And (ISNULL(d0.VendorName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "   ) "
                        Case Else           ' ALL
                            ' DO Nothing
                    End Select
                End If
                ' -- End - Search ----------------------------------------

                ' -- Selection Criteria ----------------------------------
                ' Customer; Buyer; Department 
                strSql &= FrontObject.GetMultiSelectionHelp("d0.CustomerID  ", Trim(arrParamString(81)))
                strSql &= FrontObject.GetMultiSelectionHelp("d0.BuyerID  ", Trim(arrParamString(82)))
                strSql &= FrontObject.GetMultiSelectionHelp("d0.DeptID  ", Trim(arrParamString(83)))
                'If Trim(arrParamString(84)) <> "" Then strSql &= " And d0.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")

                ' Vendor; Vendor Contact 
                strSql &= FrontObject.GetMultiSelectionHelp("d0.VendorID  ", Trim(arrParamString(84)))
                strSql &= FrontObject.GetMultiSelectionHelp("d0.VendorContactID  ", Trim(arrParamString(85)))

                ' Team; MR; QR; LR; QPA
                strSql &= FrontObject.GetMultiSelectionHelp("d0.TeamID  ", Trim(arrParamString(86)))
                strSql &= FrontObject.GetMultiSelectionHelp("d0.MRID  ", Trim(arrParamString(87)))
                strSql &= FrontObject.GetMultiSelectionHelp("d0.QRID  ", Trim(arrParamString(88)))
                strSql &= FrontObject.GetMultiSelectionHelp("d0.LRID  ", Trim(arrParamString(89)))
                strSql &= FrontObject.GetMultiSelectionHelp("d0.QPAID  ", Trim(arrParamString(90)))

                ' Season; Currency; Price Term; Payment Term; Shipment Term
                strSql &= FrontObject.GetMultiSelectionHelp("d0.SeasonID  ", Trim(arrParamString(91)))
                strSql &= FrontObject.GetMultiSelectionHelp("d0.CurrencyID  ", Trim(arrParamString(92)))
                strSql &= FrontObject.GetMultiSelectionHelp("d0.PriceTermID  ", Trim(arrParamString(93)))
                strSql &= FrontObject.GetMultiSelectionHelp("d0.PayTermID  ", Trim(arrParamString(94)))
                strSql &= FrontObject.GetMultiSelectionHelp("d0.ShipmentTermsID  ", Trim(arrParamString(95)))

                If strList <> "" Then strSql &= " And " & strList

                strSql &= " Order By FileLogID Desc, EDIpRowID "
                ' --------------------------------------------------------

                Dataset = CommonFxn.GetData(strSql)
                dtDtl = Dataset.Tables(0)

        End Sub
        Public Sub FillGridPO()
            Dim strFileLogID, strAnchorEDIPOEntry, strAnchorEDIFile, strValue, strValue1, strTooltip As String
            Dim j, intSkipped, intNotProcessed, intNotMapped, intOkayToProcess As Integer
            Dim blnMap, blnProcess, blnDelete, blnSkip, blnFileRepeat As Boolean

            blnMap = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
            If Not blnProcess Then blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnSkip = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            Response.Write("<tr>")
            Response.Write("<td nowap colspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite Bold XXSmall'>File</td>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Status</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Existing PO</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Earlier<br />EDI</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>PO No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Buyer PO Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Customer</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Customer<br />Department</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Buyer</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Vendor</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Vendor<br /> Contact</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>M R</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightSilver'>Team</td>")
            Response.Write("<td align='center' valign='middle'  class='silver Bold XXSmall BorderTopSilver BorderRightSilver'>Select")
            If (blnMap Or blnDelete Or blnSkip) Then
                'Response.Write("<br/><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                Response.Write("<br/><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='SetcheckAll(this.checked)' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            strFileLogID = "" : intSkipped = 0 : intNotProcessed = 0 : intNotMapped = 0 : intOkayToProcess = 0
            Dim intStartRow As Integer

            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                blnFileRepeat = dtDtl.Rows(j).Item("FileLogID") = Trim(strFileLogID)

                strAnchorEDIPOEntry = "javascript:CallForm(" & Chr(34) & "EDI" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("EdipRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                strAnchorEDIFile = "ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/" _
                                & Trim(dtDtl.Rows(j).Item("FileLogID")) & "." & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & Chr(34) & ")"

                ' ------- Build Tooltip --------------------
                strTooltip = ""
                If IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) And IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) _
                        And Val(dtDtl.Rows(j).Item("IsMapped")) < 1 And Trim(dtDtl.Rows(j).Item("MappingString")) <> "" _
                        And Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[Not Mapped] body=[" & Replace(Trim(dtDtl.Rows(j).Item("MappingString")), "'", "&#039;") & "]'"
                End If
                ' ------------------------------------------

                Response.Write("<tr>")

                ' EDI File Icon
                Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderLeftSilver " & IIf(blnFileRepeat, "", "BorderTopSilver") & " XXSmall'>")
                If Not blnFileRepeat Then
                    If Trim(dtDtl.Rows(j).Item("EDIFileName")) <> "" Then
                        If Trim(dtDtl.Rows(j).Item("FileIcon")) <> "" Then
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                                & "images/" & Trim(dtDtl.Rows(j).Item("FileIcon"))
                        Else
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                        End If
                        Response.Write("<img style='cursor: pointer' alt='View EDI File' src='" & strValue & "' onclick='" & strAnchorEDIFile & "' />")
                    Else
                        Response.Write("&nbsp;")
                    End If
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' EDI File Name
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "", "BorderTopSilver") & " XXSmall'>")
                If Not blnFileRepeat Then
                    Response.Write("<a class='AncHomePage' href='javascript:" & strAnchorEDIFile & "'>" & Trim(dtDtl.Rows(j).Item("EDIFileName")) & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Status Icon
                If Not IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recProcessDt"), intDtFormat, True, True)
                ElseIf Not IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossGrey) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recSkipDt"), intDtFormat, True, True)
                ElseIf Val(dtDtl.Rows(j).Item("IsMapped")) = 1 Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recDt"), intDtFormat, True, True)
                Else
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recAddDt"), intDtFormat, True, True)
                End If

                Response.Write("<td width='1%' align='center' valign='top' " & strTooltip & " class='" & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("    <img src='" & strValue & "' />")
                Response.Write("</td>")

                ' Status Date
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & strValue1 & "</a>")
                Response.Write("&nbsp;</td>")

                ' Existing PO ID
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                strValue = "javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("BuyerPoID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                Response.Write("<a class='AncHomePage' href='" & strValue & "'>" & FrontObject.removeZeros(dtDtl.Rows(j).Item("BuyerPOID"), 3) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Earlier EDI
                Response.Write("<td align='center' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " questions XXSmall'>")
                Response.Write("" & Format(dtDtl.Rows(j).Item("EarlierImportedCount"), "#") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Buyer PO No.
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("BuyerPONo")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Buyer PO Date
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("BuyerPODt"), intDtFormat, True, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Customer
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Customer")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Customer Department
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("DeptName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Buyer
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("BuyerName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Vendor
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("VendorName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Vendor Contact
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("VendorContact")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' MR
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & IIf(Trim(dtDtl.Rows(j).Item("MRName")) <> "", Trim(dtDtl.Rows(j).Item("MRName")), IIf(Trim(dtDtl.Rows(j).Item("MRName1")) <> "", Trim(dtDtl.Rows(j).Item("MRName1")), Trim(dtDtl.Rows(j).Item("MR")))) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Team
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("TeamName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Remove Checkbox
                Response.Write("<td align='center' valign='top' class='BorderRightSilver " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                If (blnMap Or blnDelete Or blnSkip) Then
                    strValue = dtDtl.Rows(j).Item("EdipRowID") _
                        & "|!|" & dtDtl.Rows(j).Item("EDIFileName") _
                        & "|!|" & dtDtl.Rows(j).Item("BuyerPONo")
                    Response.Write("<input type='checkbox' id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "' value='" & strValue & "' " & IIf(IsDBNull(dtDtl.Rows(j).Item("recProcessDt")), "", " disabled ") & " />")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")

                ' If Not IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) Or Not IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) Then intRework += 1

                If Not IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) Then intSkipped += 1
                If IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) Then intNotProcessed += 1
                If IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) _
                    And IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) _
                    And dtDtl.Rows(j).Item("IsMapped") = 0 Then intNotMapped += 1
                If IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) _
                    And IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) _
                    And dtDtl.Rows(j).Item("IsMapped") > 0 Then intOkayToProcess += 1

                strFileLogID = Trim(dtDtl.Rows(j).Item("FileLogID"))

            Next
            Response.Write("<tr><td>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value=" & j & "'/>")
            Response.Write("</td></tr>")

            Response.Write("<tr><td colspan='16' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")

            btnRework.Visible = intSkipped > 0 And blnSkip
            btnRemove.Visible = blnDelete And intNotProcessed > 0
            btnMap.Visible = blnMap And intNotMapped > 0
            btnProcess.Visible = blnProcess And intOkayToProcess > 0
            btnSkip.Visible = blnSkip And intNotProcessed > 0
        End Sub
#End Region

#Region " Sample Request Navigation "
        Private Sub FillDataSR(Optional ByVal strList As String = "")
            Dim strSql, strValue As String

            ' ----- Load Data -----------------------------------------------------------
            strSql = "Select d0.pRowID As EDIpRowID, d0.IsMapped, ISNULL(d0.MappingString,'') as MappingString, " & _
                " d0.CustomerID,  ISNULL(Cust.DisplayName,d0.ClientName) as Customer, " & _
                " ISNull(d0.VendorID,'') As VendorID, VendorName = (Case When Vend.DisplayName is null Then ISNULL(d0.VendorName,'') Else Vend.DisplayName End), " & _
                " d0.ClientItemCode, d0.VendorItemCode, d0.Colours, d0.Program, Description, " & _
                " DeptName = (Case When gdDept.MainDescr is null Then ISNULL(d0.DeptName,'') Else gdDept.MainDescr End), " & _
                " ISNull(d0.CurrencyName,'') As CurrencyName, " & _
                " ISNull(d0.DeptID,'') As DeptID, " & _
                " ISNull(d0.BuyerID,'') As BuyerID, ISNull(d0.CurrencyID,'') As CurrencyID,  " & _
                " ISNULL(d0.TeamID, '') as TeamID, '' as TeamName ,    " & _
                " ISNULL(d0.MRID, '') as MRID, MR = (Case When umMR.UserName is null Then ISNULL(d0.MRName,'') Else umMR.UserName End),   ISNULL(d0.QRID, '') as QRID,  " & _
                " ISNULL(d0.QrName,'') as QR,  ISNULL(d0.LRID, '') as LRID, ISNULL(d0.LRName,'') as LR,  ISNULL(d0.QPAID, '') as QPAID, ISNULL(d0.QPAName,'') as QPA,   " & _
                " ISNULL(d0.ProductCategory,'') as ProductCategory, ISNULL(d0.Product,'') as Product, " & _
                " ISNull(fl.EDIProfileID,'') As EDIProfileID,  fl.pRowID as FileLogID, ISNull(fl.EDIFileName,'') As EDIFileName, fl.ImportDt,   " & _
                " fl.EDIFileCreationDate, fl.EDIFileModificationDate, fl.EDIFileSize, fl.EDIFileExtn, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(fl.EDIFileExtn)),'') As FileIcon,   " & _
                " ISNULL(ISNULL(d0.NewSampleRequestID, d0.SampleRequestID),'') As ExistingSR, " & _
                " (Select Count(*) From EDIImportFileDataSR0 pd0 " & _
                "         Inner Join EDIUploadFileLog pfl on pfl.pRowID = d0.EDIFileID     " & _
                "         Where pfl.EDIProfileID = fl.EDIProfileID " & _
                "               And ISNULL(Convert(varchar(500),pd0.CustomerID),pd0.ClientName) = ISNULL(Convert(varchar(500),d0.CustomerID),d0.ClientName) " & _
                "               And ISNULL(Convert(varchar(500),pd0.VendorID),pd0.VendorName) = ISNULL(Convert(varchar(500),d0.VendorID),d0.VendorName) " & _
                "               And ISNULL(Convert(varchar(500),pd0.SRItemID),pd0.ClientItemCode) = ISNULL(Convert(varchar(500),d0.SRItemID),d0.ClientItemCode) " & _
                "               And pd0.EDIFileID < d0.EDIFileID) As EarlierImportedCount,  " & _
                " d0.recSkipDt, d0.recProcessDt, d0.recAddDt, d0.recDt " & _
                " From EDIImportFileDataSR0 d0  " & _
                " INNER JOIN EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID   " & _
                " INNER JOIN EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID   " & _
                " LEFT JOIN AssoHeader Cust On Cust.pRowID = d0.CustomerID   " & _
                " INNER JOIN sysData22 sys On sys.GenID = '61' And sys.MainID = pl.EDIType    " & _
                " LEFT JOIN AssoHeader Vend On Vend.pRowID = d0.VendorID   " & _
                " LEFT JOIN AssoContact AssoBuy On AssoBuy.pRowID = d0.BuyerID   " & _
                " LEFT JOIN AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = d0.DeptID   " & _
                " LEFT JOIN GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID  Left Join TeamHdr Team On Team.pRowID = d0.TeamID   " & _
                " LEFT JOIN SubTeamHeader umMR on umMR.pRowID = d0.MRID " & _
                " WHERE pl.EDIType = '" & cboEDIType.SelectedValue & "' And fl.EDIProfileID = '" & cboProfile.SelectedValue & "' "
            ' ---------------------------------------------------------------------------

            ' -- EDI FIle Log ID --------------------------------------------------------
            If Trim(sEDIFileLogID) <> "" Then strSql &= " And d0.EDIFileID = '" & Trim(sEDIFileLogID) & "' "
            ' ---------------------------------------------------------------------------

            ' -- Team wise Rights -------------------------------------------------------
            If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002") Then
                ' Check for Team based on Mapped Customer
                strSql &= " And ( d0.CustomerID is null Or d0.CustomerID in " & _
                    "                   ( Select ta.AssoID From TeamAssociate ta" & _
                    "                       Inner join SubTeamDtl sd on sd.SubTeamHdrID = ta.SubTeamID " & _
                    "                       Where ta.AssoID = d0.CustomerID And sd.UserID = '" & CommonFxn.User.ID & "' " & _
                    "                   ) " & _
                    "           ) "

                ' Check for Team based on Mapped Department
                strSql &= " And ( d0.DeptID is null Or d0.DeptID in " & _
                    "                  ( Select ta.DeptID From TeamAssociate ta" & _
                    "                       Inner join SubTeamDtl sd on sd.SubTeamHdrID = ta.SubTeamID " & _
                    "                       Where ta.AssoID = d0.CustomerID And ta.DeptID = d0.DeptID " & _
                    "                               And sd.UserID = '" & CommonFxn.User.ID & "' " & _
                    "                   ) " & _
                    "           ) "

                ' Check for Team based on Mapped MR
                strSql &= " And ( d0.MRID is null Or d0.MRID in " & _
                    "                  ( Select sd.SubTeamHdrID From SubTeamDtl sd " & _
                    "                       Where sd.SubTeamHdrID = d0.MRID And sd.UserID = '" & CommonFxn.User.ID & "' " & _
                    "                   ) " & _
                    "           ) "
            End If
            ' ---------------------------------------------------------------------------

            ' -- Free Search ------------------------------------------------------------
            If Trim(txtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                strSql &= " And (d0.pRowID = '" & FrontObject.PadZeros(Replace(Trim(strValue), "'", "''"), 3) & "' " & _
                    " Or ISNULL(Cust.DisplayName,d0.ClientName) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Vend.DisplayName,d0.VendorName) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.CurrencyName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.ClientItemCode,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.VendorItemCode,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
            End If
            ' ---------------------------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 2, 98, 99, 4           ' 2 - Buyer PO Date; 11 - Date of Import; 4 - Date of Process; 15 - Skip Date; 98 - Date of Modified
                    strValue = IIf(Val(arrParamString(24)) = 98, "D0.recDt", IIf(Val(arrParamString(24)) = 15, "D0.recSkipDt", IIf(Val(arrParamString(24)) = 4, "D0.recProcessDt", IIf(Val(arrParamString(24)) = 11, "D0.recAddDt", "fl.ImportDt"))))
                    strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- EDI Status ----------------------------------------
            If Page.IsPostBack OrElse iEDIStatus = 0 Then iEDIStatus = Val(arrParamString(26))
            Select Case iEDIStatus
                Case 0                  ' 1 - Pending 
                    strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null "

                Case 2                  ' 2 - Not Mapped
                    strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null And IsMapped = 0"

                Case 3                  ' 3 - Mapped but Not Processed
                    strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null And IsMapped = 1"

                Case 4                  ' 4 - Processed
                    strSql &= " And d0.recProcessDt is not null "

                Case 15                  ' 4 - Skipped
                    strSql &= " And d0.recSkipDt is not null "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- EDI Status ----------------------------------------

            '' -- SR Status ----------------------------------------
            Select Case Val(arrParamString(27))
                Case 1                  ' 1- New SR's
                    strSql &= " And d0.SampleRequestID is null "

                Case 2        ' 2 - Existing SR's
                    strSql &= " And d0.SampleRequestID is not null "

                    'Case 50                     ' 65 - Item Cancelled
                    '    strSql &= " And d0.pRowID " & _
                    '        "   in (Select d1.EDIData0ID From EDIImportFileData1 d1 " & _
                    '        "           Where d1.EDIData0ID = d0.pRowID " & _
                    '        "               And d1.Status = '50' ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - SR Status ----------------------------------

            ' -- Search -------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strSql &= " And (d0.SampleRequestID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                    Case 12             ' 12 - Customer
                        strSql &= " And (ISNULL(Cust.DisplayName,d0.ClientName) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(d0.ClientItemCode,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                    Case 13             ' 13 - Vendor
                        strSql &= " And (ISNULL(d0.VendorName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                         " Or ISNULL(d0.VendorItemCode,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                         " Or ISNULL(d0.HTS,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                    Case Else           ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department 
            strSql &= FrontObject.GetMultiSelectionHelp("d0.CustomerID  ", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp("d0.VendorID  ", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp("d0.SeasonID  ", Trim(arrParamString(83)))
            'If Trim(arrParamString(84)) <> "" Then strSql &= " And d0.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")

            strSql &= FrontObject.GetMultiSelectionHelp("d0.TeamID  ", Trim(arrParamString(85)))
            strSql &= FrontObject.GetMultiSelectionHelp("d0.MRID  ", Trim(arrParamString(86)))
            'If Trim(arrParamString(87)) <> "" Then strSql &= " And d0.QRID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ")")
            'If Trim(arrParamString(88)) <> "" Then strSql &= " And d0.LRID " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ")")
            'If Trim(arrParamString(89)) <> "" Then strSql &= " And d0.QPAID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ")")

            If strList <> "" Then strSql &= " And " & strList

            strSql &= " Order By FileLogID Desc, EDIpRowID "
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)

        End Sub
        Public Sub FillGridSR()
            Dim strFileLogID, strAnchorEDIPOEntry, strAnchorEDIFile, strValue, strValue1, strTooltip As String
            Dim j, intSkipped, intNotProcessed, intNotMapped, intOkayToProcess As Integer
            Dim blnMap, blnProcess, blnDelete, blnSkip, blnFileRepeat As Boolean

            blnMap = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
            If Not blnProcess Then blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnSkip = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")


            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td nowap colspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite Bold XXSmall'>File</td>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Status</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Existing SR</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Earlier<br />EDI</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Customer</td>")
            If Not blnSR_Spiral Then Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Customer Item #</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Vendor</td>")
            If Not blnSR_Spiral Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Vendor Item #</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Color(s)</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Season</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Team </td>")
            End If
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>M R</td>")

            If blnSR_Spiral Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>ProductCategory</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Product</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Style</td>")
            End If
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Description</td>")

            Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightSilver'>Select")
            If (blnMap Or blnDelete Or blnSkip) Then
                'Response.Write("<br/><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                Response.Write("<br/><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='SetcheckAll(this.checked)' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            strFileLogID = "" : intSkipped = 0 : intNotProcessed = 0 : intNotMapped = 0 : intOkayToProcess = 0
            Dim intStartRow As Integer

            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                blnFileRepeat = dtDtl.Rows(j).Item("FileLogID") = Trim(strFileLogID)

                strAnchorEDIPOEntry = "javascript:CallForm(" & Chr(34) & IIf(Not blnSR_Spiral, "ESR", "ESRAD") & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("EdipRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                strAnchorEDIFile = "EDI_ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/" _
                                & Trim(dtDtl.Rows(j).Item("FileLogID")) & "." & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & Chr(34) & ")"

                ' ------- Build Tooltip --------------------
                strTooltip = ""
                If IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) And IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) _
                        And Val(dtDtl.Rows(j).Item("IsMapped")) < 1 And Trim(dtDtl.Rows(j).Item("MappingString")) <> "" _
                        And Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[Not Mapped] body=[" & Replace(Trim(dtDtl.Rows(j).Item("MappingString")), "'", "&#039;") & "]'"
                End If
                ' ------------------------------------------

                Response.Write("<tr>")

                ' EDI File Icon
                Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderLeftSilver " & IIf(blnFileRepeat, "", "BorderTopSilver") & " XXSmall'>")
                If Not blnFileRepeat Then
                    If Trim(dtDtl.Rows(j).Item("EDIFileName")) <> "" Then
                        If Trim(dtDtl.Rows(j).Item("FileIcon")) <> "" Then
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                                & "images/" & Trim(dtDtl.Rows(j).Item("FileIcon"))
                        Else
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                        End If
                        Response.Write("<img style='cursor: pointer' alt='View EDI File' src='" & strValue & "' onclick='" & strAnchorEDIFile & "' />")
                    Else
                        Response.Write("&nbsp;")
                    End If
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' EDI File Name
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "", "BorderTopSilver") & " XXSmall'>")
                If Not blnFileRepeat Then
                    Response.Write("<a class='questions' href='javascript:" & strAnchorEDIFile & "'>" & Trim(dtDtl.Rows(j).Item("EDIFileName")) & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Status Icon
                If Not IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recProcessDt"), intDtFormat, True, True)
                ElseIf Not IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossGrey) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recSkipDt"), intDtFormat, True, True)
                ElseIf Val(dtDtl.Rows(j).Item("IsMapped")) = 1 Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recDt"), intDtFormat, True, True)
                Else
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recAddDt"), intDtFormat, True, True)
                End If

                Response.Write("<td width='1%' align='center' valign='top' " & strTooltip & " class='" & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("    <img src='" & strValue & "' />")
                Response.Write("</td>")

                ' Status Date
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & strValue1 & "</a>")
                Response.Write("&nbsp;</td>")

                ' Existing SR ID
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "SRE" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("ExistingSR")) & Chr(34) & ")"
                Response.Write("<a class='AncHomePage' href='" & strValue & "'>" & FrontObject.removeZeros(dtDtl.Rows(j).Item("ExistingSR"), 3) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Earlier EDI
                Response.Write("<td align='center' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " questions XXSmall'>")
                Response.Write("" & Format(dtDtl.Rows(j).Item("EarlierImportedCount"), "#") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Customer
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Customer")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Customer Item Ref No.
                If Not blnSR_Spiral Then
                    Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("ClientItemCode")) & "</a>")
                    Response.Write("&nbsp;</td>")
                End If

                ' Vendor
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & dtDtl.Rows(j).Item("VendorName") & "</a>")
                Response.Write("&nbsp;</td>")

                If Not blnSR_Spiral Then
                    ' Vendor Item Ref No.
                    Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("VendorItemCode")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Color String
                    Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Colours")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Season
                    Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Program")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Division / Team
                    Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("TeamName")) & "</a>")
                    Response.Write("&nbsp;</td>")
                End If

                ' MR
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("MR")) & "</a>")
                Response.Write("&nbsp;</td>")

                If blnSR_Spiral Then
                    ' Product Category
                    Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("ProductCategory")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Product
                    Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Product")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Item 
                    Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("ClientItemCode")) & "</a>")
                    Response.Write("&nbsp;</td>")
                End If

                ' Description
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Description")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Remove Checkbox
                Response.Write("<td align='center' valign='top' class='BorderRightSilver " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                If (blnMap Or blnDelete Or blnSkip) Then
                    strValue = dtDtl.Rows(j).Item("EdipRowID") _
                        & "|!|" & dtDtl.Rows(j).Item("EDIFileName") _
                        & "|!|" & IIf(Trim(dtDtl.Rows(j).Item("ClientItemCode")) <> "", "Customer Ref: " & Trim(dtDtl.Rows(j).Item("ClientItemCode")), "Vendor Ref: " & Trim(dtDtl.Rows(j).Item("VendorItemCode")))
                    Response.Write("<input type='checkbox' id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "' value='" & strValue & "' " & IIf(IsDBNull(dtDtl.Rows(j).Item("recProcessDt")), "", " disabled ") & " />")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")

                ' If Not IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) Or Not IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) Then intRework += 1

                If Not IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) Then intSkipped += 1
                If IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) Then intNotProcessed += 1
                If IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) _
                    And IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) _
                    And dtDtl.Rows(j).Item("IsMapped") = 0 Then intNotMapped += 1
                If IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) _
                    And IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) _
                    And dtDtl.Rows(j).Item("IsMapped") > 0 Then intOkayToProcess += 1

                strFileLogID = Trim(dtDtl.Rows(j).Item("FileLogID"))

            Next

            Response.Write("<tr><td>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value=" & j & "'/>")
            Response.Write("</td></tr>")
            Response.Write("<tr><td colspan='" & (11 + IIf(blnSR_Spiral, 3, 5)) & "' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")

            btnRework.Visible = blnSkip And intSkipped > 0
            btnRemove.Visible = blnDelete And intNotProcessed > 0
            btnMap.Visible = Not blnSR_Spiral AndAlso blnMap And intNotMapped > 0
            btnProcess.Visible = blnProcess And intOkayToProcess > 0
            btnSkip.Visible = blnSkip And intNotProcessed > 0

            btnAutoMap.Visible = blnSR_Spiral AndAlso blnMap And intNotMapped > 0
            btnAutoProcess.Visible = blnSR_Spiral AndAlso blnProcess And intOkayToProcess > 0
        End Sub
#End Region

#Region " Logistic Navigation "
        Private Sub FillDataCO(Optional ByVal strList As String = "")
            Dim strSql As String

            ' ------- Load Profile Details ----------------------------------------------
            strSql = "Select sys.MainDescr as EDITypeDs, ediProfile.ProfileName, ediProfile.FileType, ediProfile.FileExtn, Isnull(ediProfile.WORKTYPE,0) As WORKTYPE " & _
                " From EDIProfileHdr ediProfile " & _
                " Inner Join sysData22 sys On sys.GenID = '61' And sys.MainID = ediProfile.EDIType " & _
                " Where ediProfile.pRowID = '" & Trim(cboProfile.SelectedValue) & "' "
            ' ---------------------------------------------------------------------------
            ' ------- Load List of Files already Uploaded -------------------------------
            strSql &= "             " & Chr(253) & "            " & _
                " Select ediFile.pRowID, ediFile.EDIFileName, ediFile.EDIFileExtn, " & _
                " ediFile.EDIFileCreationDate, ediFile.EDIFileModificationDate, ediFile.EDIFileSize, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft " & _
                "               Where ft.FileExtn = Upper(ediFile.EDIFileExtn)),'') As FileIcon, " & _
                " ediFile.ImportDt, ediFile.recUser, ISNULL(um.UserName,'') as recUserName, ediFile.recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, 0 as recDirty, umProc.UserName As recProcessUser, recProcessDt " & _
                " From EDIUploadFileLog ediFile " & _
                " Left Join UserMaster um On um.pUserID = ediFile.recUser " & _
                " Left Join UserMaster umProc On umProc.pUserID = ediFile.recProcessUser " & _
                " Where 1=1  And  EDIProfileID='" & Trim(cboProfile.SelectedValue) & "'"
            If strList <> "" Then strSql &= " And " & strList

            If Trim(txtSearch.Value) <> "" Then
                strSql &= " And (ediFile.FileName like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') "
            End If
            strSql &= " Order by ediFile.pRowID Desc "
            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(1)

            ' --- Set Profile Value ----------------------------------
            If Dataset.Tables(0).Rows.Count > 0 Then
                strEDITypeDs = Dataset.Tables(0).Rows(0).Item("EDITypeDs")
                strProfileDs = Dataset.Tables(0).Rows(0).Item("ProfileName")
                strProfileFileType = Dataset.Tables(0).Rows(0).Item("FileType")
                strProfileFileExtn = Dataset.Tables(0).Rows(0).Item("FileExtn")
                iWorkType = Val(Dataset.Tables(0).Rows(0).Item("WORKTYPE"))
            End If
            ' --------------------------------------------------------

        End Sub
        Public Sub FillGridCO()
            Dim strAnchorEDIFile, strValue, strFileName, strFileID As String
            Dim j As Integer
            Dim blnDelete As Boolean

            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")


            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderTopSilver BorderBottomSilver' colspan='2'>File Name</td>")
            Response.Write("<td colspan='7' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopSilver BorderBottomWhite'>File Statistics</td>")
            If blnDelete Then
                Response.Write("<td rowspan='2' valign=middle align=center class='silver Bold XXSmall BorderLeftWhite BorderRightSilver BorderTopSilver BorderBottomSilver'>Select")
                'If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br/><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='SetcheckAll(this.checked)' />")

                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Size</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Date Created</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Date Modified</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Uploaded On</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Uploaded By</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Processed By</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Processed On</td>")

            Response.Write("</tr>")
            '-------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorEDIFile = "ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/" _
                    & Trim(dtDtl.Rows(j).Item("pRowID")) & "." & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & Chr(34) & ")"

                strFileName = Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/" _
                    & Trim(dtDtl.Rows(j).Item("pRowID")) & "." & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & Chr(34)
                strFileID = Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34)

                Response.Write("<tr>")

                ' File Icon
                Response.Write("<td width='1%' class=' BorderLeftSilver BorderBottom' align=left valign=top Nowrap>")
                If Trim(dtDtl.Rows(j).Item("EDIFileName")) <> "" Then
                    If Trim(dtDtl.Rows(j).Item("FileIcon")) <> "" Then
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                            & "images/" & Trim(dtDtl.Rows(j).Item("FileIcon"))
                    Else
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                    End If
                    Response.Write("<img style='cursor: pointer' alt='View EDI File' src='" & strValue & "' onclick='" & strAnchorEDIFile & "' />")
                End If

                ' EDI FIle Name
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='javascript:" & strAnchorEDIFile & "'>" & Trim(dtDtl.Rows(j).Item("EDIFileName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' File Size
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIFile & "'>" & Format(dtDtl.Rows(j).Item("EDIFileSize"), "##,##0") & " KB</a>")
                Response.Write("&nbsp;</td>")

                ' Date Created
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIFile & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("EDIFileCreationDate"), intDtFormat, True, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Date Modified 
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIFile & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("EDIFileModificationDate"), intDtFormat, True, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Uploaded On 
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIFile & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recDt"), intDtFormat, True, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Uploaded by
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIFile & "'>" & Trim(dtDtl.Rows(j).Item("recUserName")) & "</a>")
                Response.Write("&nbsp;</td>")


                ' Processed by
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:ConfirmAndProcess(" & strFileName & ", " & strFileID & ")'>" & Trim(IIf(dtDtl.Rows(j).Item("recProcessUser") Is System.DBNull.Value, "Not Processed", dtDtl.Rows(j).Item("recProcessUser"))) & "</a>")
                Response.Write("&nbsp;</td>")
                ' Processed On 
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIFile & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recProcessDt"), intDtFormat, True, True) & "</a>")
                Response.Write("&nbsp;</td>")

                If (blnDelete) Then
                    Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom BorderRightSilver XXSmall'>")
                    strValue = dtDtl.Rows(j).Item("pRowID") _
                      & "|!|" & dtDtl.Rows(j).Item("EDIFileName")

                    Response.Write("<input type='checkbox' id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "' value='" & strValue & "'>")
                    Response.Write("&nbsp;</td>")
                End If
            Next
            Response.Write("<tr><td>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value=" & j & "'/>")
            Response.Write("</td></tr>")
            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & 9 + IIf(blnDelete, 1, 0) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")

            '-----Set Status Of buttons-------------------------
            btnRework.Visible = False
            btnRemove.Visible = False
            btnMap.Visible = False
            btnProcess.Visible = False
            btnSkip.Visible = False
            btnRemove.Visible = blnDelete And dtDtl.Rows.Count > 0
        End Sub
#End Region

#Region "MRP Navigation"
        Private Sub FillDataMRP(Optional ByVal strList As String = "")
            Dim strSql As String
            ' ------- Load Profile Details ----------------------------------------------
            strSql = "Select sys.MainDescr as EDITypeDs, ediProfile.ProfileName, ediProfile.FileType, ediProfile.FileExtn " & _
                " From EDIProfileHdr ediProfile " & _
                " Inner Join sysData22 sys On sys.GenID = '61' And sys.MainID = ediProfile.EDIType " & _
                " Where ediProfile.pRowID = '" & Trim(cboProfile.SelectedValue) & "' "
            ' ---------------------------------------------------------------------------
            ' ------- Load List of Files already Uploaded -------------------------------
            strSql &= "             " & Chr(253) & "            " & _
                " Select filelog.pRowID ,filelog.EDIFileName,pHdr.BuyerPONo,mHdr.pRowID as EDIMRPID,CustomerItemRef,iMst.IntroCode,Cus.DisplayName as Customer, " & _
                " Ven.DisplayName as Vendor,mHdr.recAddDt as EDIDt , " & _
                " (case when Isnull(MRPID,'')='' then 'Not Mapped' else 'Mapped' end) as Status, " & _
                " Isnull(filelog.EDIFileExtn,'') as EDIFileExtn, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft  Where ft.FileExtn = Upper(filelog.EDIFileExtn)),'') As FileIcon,Isnull(mHdr.MRPID,'') as MRPID,Isnull(pIDtl.pRowID,'') as PoItemDtlID " & _
                " from EDIPOMRPHdr mHdr " & _
                " Inner Join PoItemDtl pIDtl on pIDtl.pRowID=mHdr.POItemDtlID " & _
                " Inner Join PoItemHdr pIHdr On pIHdr.pRowID=pIDtl.PoItemHdrID " & _
                " Inner Join PoHdr pHdr on pHdr.pRowID=pIHdr.POID " & _
                " Inner Join ItemMst iMst on iMst.pRowID=pIDtl.ItemID " & _
                " Inner JOin EDIUploadFileLog filelog on filelog.pRowID=mHdr.EDIFileName " & _
                " Left Join AssoHeader Cus on Cus.pRowID=pHdr.CustomerID " & _
                " Left Join AssoHeader Ven on Ven.pRowID=pHdr.VendorID where 1=1 "


            If Trim(txtSearch.Value) <> "" Then
                strSql &= "  And (filelog.EDIFileName like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' Or " & _
                          "  lTrim(rtrim(Upper(pHdr.BuyerPONo))) like '%" & UCase(Replace(Trim(txtSearch.Value), "'", "''")) & "%' ) "
            End If
            strSql &= " Order by filelog.pRowID Desc "
            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(1)

            ' --- Set Profile Value ----------------------------------
            If Dataset.Tables(0).Rows.Count > 0 Then
                strEDITypeDs = Dataset.Tables(0).Rows(0).Item("EDITypeDs")
                strProfileDs = Dataset.Tables(0).Rows(0).Item("ProfileName")
                strProfileFileType = Dataset.Tables(0).Rows(0).Item("FileType")
                strProfileFileExtn = Dataset.Tables(0).Rows(0).Item("FileExtn")
            End If
            ' --------------------------------------------------------
        End Sub
        Public Sub FillGridMRP()
            Dim strAnchorEDIFile, strValue, strFileName, strFileID, strAnchorEDIMRPEntry, EDIFilepRowID As String
            Dim j As Integer
            Dim blnDelete, blnFileRepeat As Boolean

            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")


            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderTopSilver BorderBottomSilver' colspan='2'>File Name</td>")
            Response.Write("<td colspan='7' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopSilver BorderBottomWhite'>MRP Details</td>")
            If blnDelete Then
                Response.Write("<td rowspan='2' valign=middle align=center class='silver Bold XXSmall BorderLeftWhite BorderRightSilver BorderTopSilver BorderBottomSilver'>Select")
                'If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br/><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='SetcheckAll(this.checked)' />")

                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Buyer Po No</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Customer</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Vendor</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Uploaded On</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Cutomer Item Ref</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Item Code</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Status</td>")

            Response.Write("</tr>")
            '-------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim intStartRow As Integer
            EDIFilepRowID = ""
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                blnFileRepeat = dtDtl.Rows(j).Item("pRowID") = Trim(EDIFilepRowID)
                EDIFilepRowID = Trim(dtDtl.Rows(j).Item("pRowID"))
                strAnchorEDIFile = "ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/" _
                    & Trim(dtDtl.Rows(j).Item("pRowID")) & "." & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & Chr(34) & ")"

                strAnchorEDIMRPEntry = "CallForm(" & Chr(34) & "MRPEDI" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("EDIMRPID")) & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("PoItemDtlID")) & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("MRPID")) & Chr(34) & ")"

                strFileName = Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/" _
                    & Trim(dtDtl.Rows(j).Item("pRowID")) & "." & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & Chr(34)
                strFileID = Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34)

                Response.Write("<tr>")

                ' EDI File Icon
                Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderLeftSilver " & IIf(blnFileRepeat, "", "BorderTopSilver") & " XXSmall'>")
                If Not blnFileRepeat Then
                    If Trim(dtDtl.Rows(j).Item("EDIFileName")) <> "" Then
                        If Trim(dtDtl.Rows(j).Item("FileIcon")) <> "" Then
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                                & "images/" & Trim(dtDtl.Rows(j).Item("FileIcon"))
                        Else
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                        End If
                        Response.Write("<img style='cursor: pointer' alt='View EDI File' src='" & strValue & "' onclick='" & strAnchorEDIFile & "' />")
                    Else
                        Response.Write("&nbsp;")
                    End If
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' EDI File Name
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "", "BorderTopSilver") & " XXSmall'>")
                If Not blnFileRepeat Then
                    Response.Write("<a class='AncHomePage' href='javascript:" & strAnchorEDIFile & "'>" & Trim(dtDtl.Rows(j).Item("EDIFileName")) & "</a>")
                End If
                Response.Write("&nbsp;</td>")



                '' File Icon
                'Response.Write("<td width='1%' class=' BorderLeftSilver BorderBottom' align=left valign=top Nowrap>")
                'If Trim(dtDtl.Rows(j).Item("EDIFileName")) <> "" Then
                '    If Trim(dtDtl.Rows(j).Item("FileIcon")) <> "" Then
                '        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                '            & "images/" & Trim(dtDtl.Rows(j).Item("FileIcon"))
                '    Else
                '        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                '    End If
                '    Response.Write("<img style='cursor: pointer' alt='View EDI File' src='" & strValue & "' onclick='" & strAnchorEDIFile & "' />")
                'End If

                '' EDI FIle Name
                'Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall'>")
                'Response.Write("<a class='questions' href='javascript:" & strAnchorEDIFile & "'>" & Trim(dtDtl.Rows(j).Item("EDIFileName")) & "</a>")
                'Response.Write("&nbsp;</td>")

                ' BuyerPONO
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIMRPEntry & "'>" & dtDtl.Rows(j).Item("BuyerPONo") & "</a>")
                Response.Write("&nbsp;</td>")


                ' Customer
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIMRPEntry & "'>" & dtDtl.Rows(j).Item("Customer") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Vendor
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIMRPEntry & "'>" & dtDtl.Rows(j).Item("Vendor") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Uploaded On 
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIMRPEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("EDIDt"), intDtFormat, True, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' CustomerItemRef
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIMRPEntry & "'>" & Trim(dtDtl.Rows(j).Item("CustomerItemRef")) & "</a>")
                Response.Write("&nbsp;</td>")


                ' IntroCode
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIMRPEntry & "'>" & Trim(dtDtl.Rows(j).Item("IntroCode")) & "</a>")
                Response.Write("&nbsp;</td>")
                ' Status 
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='javascript:" & strAnchorEDIMRPEntry & "'>" & dtDtl.Rows(j).Item("Status") & "</a>")
                Response.Write("&nbsp;</td>")

                If (blnDelete) Then
                    Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom BorderRightSilver XXSmall'>")
                    strValue = dtDtl.Rows(j).Item("EDIMRPID") _
                      & "|!|" & dtDtl.Rows(j).Item("EDIFileName")

                    Response.Write("<input type='checkbox' id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "' value='" & strValue & "'>")
                    Response.Write("&nbsp;</td>")
                End If
            Next
            Response.Write("<tr><td>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value=" & j & "'/>")
            Response.Write("</td></tr>")
            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & 9 + IIf(blnDelete, 1, 0) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")

            '-----Set Status Of buttons-------------------------
            btnRework.Visible = False
            btnRemove.Visible = False
            btnMap.Visible = False
            btnProcess.Visible = False
            btnSkip.Visible = False
            btnRemove.Visible = blnDelete And dtDtl.Rows.Count > 0
        End Sub

#End Region


#Region " DSR Navigation "
        Private Sub FillDataDSR(Optional ByVal strList As String = "")
            Dim strSql, strValue As String

            ' ----- Load Data -----------------------------------------------------------
            strSql = " Select d0.pRowID As EDIpRowID, d0.IsMapped, d0.MappingString, d0.AWBNo, d0.AWBDate, " & _
                " ISNull(d0.InvNo,'') As InvNO, ISNULL(d0.VendorName,'') As VendorName, d0.MBL, d0.Container, d0.VesselName, " & _
                " ISNull(fl.EDIProfileID,'') As EDIProfileID, d0.ETD, d0.ETA, " & _
                " fl.pRowID as FileLogID, ISNull(fl.EDIFileName,'') As EDIFileName, fl.ImportDt, " & _
                " fl.EDIFileCreationDate, fl.EDIFileModificationDate, fl.EDIFileSize, fl.EDIFileExtn," & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(fl.EDIFileExtn)),'') As FileIcon, " & _
                " (Select Count(*) From EDI_DSR0 pd0 " & _
                "       Inner Join EDIUploadFileLog pfl on pfl.pRowID = d0.EDIFileID " & _
                "       Where pfl.EDIProfileID = fl.EDIProfileID And pd0.InvNo = d0.InvNo  " & _
                "               And pd0.EDIFileID < d0.EDIFileID) As EarlierImportedCount, " & _
                " " & _
                " d0.recSkipDt, d0.recProcessDt, d0.recAddDt, d0.recDt, Isnull(pl.WORKTYPE,0) As WORKTYPE " & _
                " From EDI_DSR0 d0 " & _
                " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
                " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
                " Inner Join sysData22 sys On sys.GenID = '61' And sys.MainID = pl.EDIType " & _
                " Left Join InvoiceHdr iHdr On iHdr.pRowID = d0.InvID " & _
                " " & _
                " Where pl.EDIType = '" & cboEDIType.SelectedValue & "' And fl.EDIProfileID = '" & cboProfile.SelectedValue & "' "
            ' ---------------------------------------------------------------------------

            ' -- EDI FIle Log ID --------------------------------------------------------
            If Trim(sEDIFileLogID) <> "" Then strSql &= " And d0.EDIFileID = '" & Trim(sEDIFileLogID) & "' "
            ' ---------------------------------------------------------------------------
            '' -- Team wise Rights -------------------------------------------------------
            'If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002") Then
            '    ' Check for Team based on Mapped Customer
            '    strSql &= " And ( d0.CustomerID is null Or d0.CustomerID in " & _
            '        "                   ( Select ta.AssoID From TeamAssociate ta" & _
            '        "                       Inner join SubTeamDtl sd on sd.SubTeamHdrID = ta.SubTeamID " & _
            '        "                       Where ta.AssoID = d0.CustomerID And sd.UserID = '" & CommonFxn.User.ID & "' " & _
            '        "                   ) " & _
            '        "           ) "

            '    ' Check for Team based on Mapped Department
            '    strSql &= " And ( d0.DeptID is null Or d0.DeptID in " & _
            '        "                  ( Select ta.DeptID From TeamAssociate ta" & _
            '        "                       Inner join SubTeamDtl sd on sd.SubTeamHdrID = ta.SubTeamID " & _
            '        "                       Where ta.AssoID = d0.CustomerID And ta.DeptID = d0.DeptID " & _
            '        "                               And sd.UserID = '" & CommonFxn.User.ID & "' " & _
            '        "                   ) " & _
            '        "           ) "

            '    ' Check for Team based on Mapped MR
            '    strSql &= " And ( d0.MRID is null Or d0.MRID in " & _
            '        "                  ( Select sd.SubTeamHdrID From SubTeamDtl sd " & _
            '        "                       Where sd.SubTeamHdrID = d0.MRID And sd.UserID = '" & CommonFxn.User.ID & "' " & _
            '        "                   ) " & _
            '        "           ) "
            'End If
            '' ---------------------------------------------------------------------------

            ' -- Free Search ------------------------------------------------------------
            If Trim(txtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                strSql &= " And (d0.InvNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.VendorName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.VesselName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.MBL,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(d0.AWBNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
            End If
            ' ---------------------------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 2, 98, 99           ' 2 - Buyer PO Date; 11 - Date of Import; 12 - Date of Process; 15 - Skip Date; 98 - Date of Modified
                    strValue = IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 15, "recSkipDt", IIf(Val(arrParamString(24)) = 12, "recProcessDt", IIf(Val(arrParamString(24)) = 11, "recAddDt", "BuyerPODt"))))
                    strSql &= " And D0." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, d0." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- EDI Status ----------------------------------------
            If Page.IsPostBack OrElse iEDIStatus = 0 Then iEDIStatus = Val(arrParamString(26))
            Select Case iEDIStatus
                Case 0                  ' 1 - Pending 
                    strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null "

                Case 2                  ' 2 - Not Mapped
                    strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null And IsMapped = 0"

                Case 3                  ' 3 - Mapped but Not Processed
                    strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null And IsMapped = 1"

                Case 4                  ' 4 - Processed
                    strSql &= " And d0.recProcessDt is not null "

                Case 15                  ' 4 - Skipped
                    strSql &= " And d0.recSkipDt is not null "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- EDI Status ----------------------------------------

            '' -- PO Status ----------------------------------------
            Select Case Val(arrParamString(27))
                Case 1                  ' 1- New Invoice
                    strSql &= " And d0.InvID is null "

                Case 2        ' 2 - Existing Invoice
                    strSql &= " And d0.InvID is not null "

                Case 50                     ' 65 - Item Cancelled
                    strSql &= " And d0.pRowID " & _
                        "   in (Select d1.EDIData0ID From EDI_DSR1 d1 " & _
                        "           Where d1.EDIData0ID = d0.pRowID " & _
                        "               And d1.Status = '50' ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - PO Status ----------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strSql &= " And (d0.InvNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                    Case 12             ' 12 - Vessel
                        strSql &= " And (ISNULL(d0.VesselName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                    Case 13             ' 13 - Vendor
                        strSql &= " And (ISNULL(d0.VendorName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                    Case Else           ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Search ----------------------------------------

            '' -- Selection Criteria ----------------------------------
            '' Customer; Buyer; Department 
            strSql &= FrontObject.GetMultiSelectionHelp("iHdr.CustomerID  ", Trim(arrParamString(81)))
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.BuyerID  ", Trim(arrParamString(82)))
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.DeptID  ", Trim(arrParamString(83)))
            'If Trim(arrParamString(84)) <> "" Then strSql &= " And d0.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")

            '' Vendor; Vendor Contact 
            strSql &= FrontObject.GetMultiSelectionHelp("iHdr.VendorID  ", Trim(arrParamString(82)))
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.VendorContactID  ", Trim(arrParamString(85)))

            '' Team; MR; QR; LR; QPA
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.TeamID  ", Trim(arrParamString(86)))
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.MRID  ", Trim(arrParamString(87)))
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.QRID  ", Trim(arrParamString(88)))
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.LRID  ", Trim(arrParamString(89)))
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.QPAID  ", Trim(arrParamString(90)))

            '' Season; Currency; Price Term; Payment Term; Shipment Term
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.SeasonID  ", Trim(arrParamString(91)))
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.CurrencyID  ", Trim(arrParamString(92)))
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.PriceTermID  ", Trim(arrParamString(93)))
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.PayTermID  ", Trim(arrParamString(94)))
            'strSql &= FrontObject.GetMultiSelectionHelp("d0.ShipmentTermsID  ", Trim(arrParamString(95)))

            If strList <> "" Then strSql &= " And " & strList

            strSql &= " Order By FileLogID Desc, EDIpRowID "
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)

        End Sub
        Public Sub FillGridDSR()
            Dim strFileLogID, strAnchorEDIPOEntry, strAnchorEDIFile, strValue, strValue1, strTooltip As String
            Dim j, intSkipped, intNotProcessed, intNotMapped, intOkayToProcess As Integer
            Dim blnMap, blnProcess, blnDelete, blnSkip, blnFileRepeat As Boolean

            blnMap = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
            If Not blnProcess Then blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnSkip = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            Response.Write("<tr>")
            Response.Write("<td nowap colspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite Bold XXSmall'>File</td>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Status</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Earlier<br />EDI</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Inv No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Vendor</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>MBL</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Container</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>Vessel Name</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>ETD</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderRightWhite'>ETA</td>")
            Response.Write("<td align='center' valign='middle'  class='silver Bold XXSmall BorderTopSilver BorderRightSilver'>Select")
            If (blnMap Or blnDelete Or blnSkip) Then
                'Response.Write("<br/><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                Response.Write("<br/><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='SetcheckAll(this.checked)' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            strFileLogID = "" : intSkipped = 0 : intNotProcessed = 0 : intNotMapped = 0 : intOkayToProcess = 0
            Dim intStartRow As Integer

            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                blnFileRepeat = dtDtl.Rows(j).Item("FileLogID") = Trim(strFileLogID)

                strAnchorEDIPOEntry = "javascript:CallForm(" & Chr(34) & "DSR" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("EdipRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                strAnchorEDIFile = "ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/" _
                                & Trim(dtDtl.Rows(j).Item("FileLogID")) & "." & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & Chr(34) & ")"

                ' ------- Build Tooltip --------------------
                strTooltip = ""
                If IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) And IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) _
                        And Val(dtDtl.Rows(j).Item("IsMapped")) < 1 And Trim(dtDtl.Rows(j).Item("MappingString")) <> "" _
                        And Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[Not Mapped] body=[" & Replace(Trim(dtDtl.Rows(j).Item("MappingString")), "'", "&#039;") & "]'"
                End If
                ' ------------------------------------------

                Response.Write("<tr>")

                ' EDI File Icon
                Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderLeftSilver " & IIf(blnFileRepeat, "", "BorderTopSilver") & " XXSmall'>")
                If Not blnFileRepeat Then
                    If Trim(dtDtl.Rows(j).Item("EDIFileName")) <> "" Then
                        If Trim(dtDtl.Rows(j).Item("FileIcon")) <> "" Then
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                                & "images/" & Trim(dtDtl.Rows(j).Item("FileIcon"))
                        Else
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                        End If
                        Response.Write("<img style='cursor: pointer' alt='View EDI File' src='" & strValue & "' onclick='" & strAnchorEDIFile & "' />")
                    Else
                        Response.Write("&nbsp;")
                    End If
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' EDI File Name
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "", "BorderTopSilver") & " XXSmall'>")
                If Not blnFileRepeat Then
                    Response.Write("<a class='AncHomePage' href='javascript:" & strAnchorEDIFile & "'>" & Trim(dtDtl.Rows(j).Item("EDIFileName")) & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Status Icon
                If Not IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recProcessDt"), intDtFormat, True, True)
                ElseIf Not IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossGrey) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recSkipDt"), intDtFormat, True, True)
                ElseIf Val(dtDtl.Rows(j).Item("IsMapped")) = 1 Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recDt"), intDtFormat, True, True)
                Else
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus) : strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recAddDt"), intDtFormat, True, True)
                End If

                Response.Write("<td width='1%' align='center' valign='top' " & strTooltip & " class='" & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("    <img src='" & strValue & "' />")
                Response.Write("</td>")

                ' Status Date
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & strValue1 & "</a>")
                Response.Write("&nbsp;</td>")

                ' Earlier EDI
                Response.Write("<td align='center' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " questions XXSmall'>")
                Response.Write("" & Format(dtDtl.Rows(j).Item("EarlierImportedCount"), "#") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Invoice No
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("InvNo")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Vendor Name
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("VendorName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' MBL
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("MBL")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Container
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                'Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Container")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Vessel
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("VesselName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' ETD
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ETD"), intDtFormat, True, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' ETA
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorEDIPOEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ETA"), intDtFormat, True, True) & "</a>")
                Response.Write("&nbsp;</td>")
              

                ' Remove Checkbox
                Response.Write("<td align='center' valign='top' class='BorderRightSilver " & IIf(blnFileRepeat, "BorderTop", "BorderTopSilver") & " XXSmall'>")
                If (blnMap Or blnDelete Or blnSkip) Then
                    strValue = dtDtl.Rows(j).Item("EdipRowID") _
                        & "|!|" & dtDtl.Rows(j).Item("EDIFileName") _
                        & "|!|" & dtDtl.Rows(j).Item("InvNo")
                    Response.Write("<input type='checkbox' id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "' value='" & strValue & "' " & IIf(IsDBNull(dtDtl.Rows(j).Item("recProcessDt")), "", " disabled ") & " />")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")

                ' If Not IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) Or Not IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) Then intRework += 1

                If Not IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) Then intSkipped += 1
                If IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) Then intNotProcessed += 1
                If IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) _
                    And IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) _
                    And dtDtl.Rows(j).Item("IsMapped") = 0 Then intNotMapped += 1
                If IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) _
                    And IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) _
                    And dtDtl.Rows(j).Item("IsMapped") > 0 Then intOkayToProcess += 1

                strFileLogID = Trim(dtDtl.Rows(j).Item("FileLogID"))

            Next
            Response.Write("<tr><td>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value=" & j & "'/>")
            Response.Write("</td></tr>")

            Response.Write("<tr><td colspan='16' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")

            btnRework.Visible = intSkipped > 0 And blnSkip
            btnRemove.Visible = blnDelete And intNotProcessed > 0
            btnMap.Visible = blnMap And intNotMapped > 0
            btnProcess.Visible = blnProcess And intOkayToProcess > 0
            btnSkip.Visible = blnSkip And intNotProcessed > 0
        End Sub
#End Region


#Region " Map, Process, Skip, Rework, & Delete "
        Protected Sub btnMap_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnMap.ServerClick, btnProcess.ServerClick, btnRemove.ServerClick, btnSkip.ServerClick, btnRework.ServerClick
            Dim strTemp, arrCheck(), arrRow(), strValue As String
            Dim i As Integer
            Dim blnSuccess As Boolean
            Dim EDIFxn As New EDIImport(CommonFxn)
            Dim EDIProc As New EDIUpdatePO(CommonFxn, strOptionID)

            'strTemp = Request("chkRemAdd")
            strTemp = Request("hdBulkActionParameter")
            If Trim(strTemp) = "" Then Exit Sub
            arrCheck = Split(strTemp, "~")
            strRemoveStatus = "" : strValue = ""
            For i = 0 To arrCheck.Length - 1
                arrRow = Split(arrCheck(i), "|!|")
                If arrRow.Length < 3 Then ReDim Preserve arrRow(2)
                If UCase(sender.id) = "BTNREMOVE" Then
                    If cboEDIType.SelectedValue = "SR" Then
                        blnSuccess = EDIFxn.DeleteEDIDataSR(arrRow(0), blnSR_Spiral)
                    ElseIf cboEDIType.SelectedValue = "MR" Then
                        blnSuccess = EDIFxn.DeleteEDIMRP(arrRow(0))
                    Else
                        blnSuccess = EDIFxn.DeleteEDIData(arrRow(0), cboEDIType.SelectedValue)
                    End If
                ElseIf UCase(sender.id) = "BTNMAP" Then
                    blnSuccess = EDIFxn.MapEDIData(cboEDIType.SelectedValue, arrRow(0), cboProfile.SelectedValue)
                ElseIf UCase(sender.id) = "BTNPROCESS" Then
                    blnSuccess = EDIProc.ProcessEDIData(cboEDIType.SelectedValue, arrRow(0), cboProfile.SelectedValue, Me.iWorkType)
                    strValue = ""
                    If Not blnSuccess Then strValue = EDIProc.ErrorMessage
                ElseIf UCase(sender.id) = "BTNSKIP" Then
                    blnSuccess = EDIFxn.SetEDIStatus(arrRow(0), 65, cboEDIType.SelectedValue, cboProfile.SelectedValue)
                ElseIf UCase(sender.id) = "BTNREWORK" Then
                    blnSuccess = EDIFxn.SetEDIStatus(arrRow(0), 0, cboEDIType.SelectedValue, cboProfile.SelectedValue)
                End If
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(blnSuccess, 1, 0) & "`" & arrRow(1) & " - " & arrRow(2) _
                    & " (" & FrontObject.removeZeros(arrRow(0), 3) & ")"
                If Trim(strValue) <> "" Then strRemoveStatus &= "@$*br*$@@$*small*$@" & strValue & "@$*/small*$@"
            Next
            If UCase(sender.id) = "BTNMAP" Then strRemoveStatus = ""
            FillData()
        End Sub

        Protected Sub btnAutoMap_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnAutoMap.ServerClick
            Dim strQry As String
            If Not blnSR_Spiral Then Return
            ' -- Refresh Data ----------------------------------------------------
            strQry = "EXEC EDIX_AutoMap @ProfileID = 'S', @recUser = '" & CommonFxn.User.ID & "', @LocID = '" & CommonFxn.ApplicationValues.Item("Location") & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Error while Auto Map data. Please try after some time.")
            End If
            ' --------------------------------------------------------------------

            AutoMapSRMultipleImages_Spiral()

            FillData()
        End Sub

        Private Sub AutoMapSRMultipleImages_Spiral()
            Dim strQry, strMultipleImage, arrMultipleImage(), strMultipleImageAction As String
            Dim iLoop, iInnerLoop, iArrLength As Integer
            Dim dt As DataTable

            strQry = ""
            iLoop = 0 : iInnerLoop = 0

            strQry = "SELECT md.pRowID, md.ProductPictureMultiple " & _
                " FROM EDIImportFileDataSR0 md " & _
                " INNER JOIN EDIUploadFileLog fl on fl.pRowID = md.EDIFileID   " & _
                " WHERE fl.EDIProfileID = 'DEL0000015'  " & _
                " AND ISNULL(ProductPictureMultiple,'') <> '' " & _
                " AND md.recProcessDt IS NULL AND md.recSkipDt IS NULL " & _
                " AND md.IsMapped = 1"

            Dataset = CommonFxn.GetData(strQry)

            If IsNothing(Dataset) OrElse Dataset.Tables.Count < 1 Then Exit Sub
            dt = Dataset.Tables(0)
            If dt.Rows.Count < 1 Then Exit Sub

            For iLoop = 0 To dt.Rows.Count - 1
                strMultipleImageAction = ""
                strMultipleImage = Trim(dt.Rows(iLoop).Item("ProductPictureMultiple"))
                arrMultipleImage = Split(strMultipleImage, "|")

                iArrLength = Val(arrMultipleImage.Length)
                If iArrLength < 1 Then Continue For

                For iInnerLoop = 0 To iArrLength - 1
                    strMultipleImageAction &= IIf(Trim(strMultipleImageAction) <> "", "|", "") & "0"
                Next

                If Trim(strMultipleImageAction) = "" Then Continue For

                strQry = " UPDATE EDIImportFileDataSR0 SET ProductPictureMultipleAction = '" & strMultipleImageAction & "' " & _
                    " WHERE pRowID = '" & Trim(dt.Rows(iLoop).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    Continue For
                End If
            Next

        End Sub

        Protected Sub btnAutoProcess_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnAutoProcess.ServerClick
            Dim EDIFxn As New EDIUpdatePO(CommonFxn, strOptionID)
            If Not blnSR_Spiral Then Return
            EDIFxn.AutoProcessSRHdr_Spiral()
            FillData()
        End Sub
#End Region

#Region " Upload File "

        Protected Sub btnUpload_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpload.ServerClick
            Dim strQry, strNewID, strFile, strFileName, strFileExtn, xtr() As String
            Dim dblFileSize As Double
            Dim dtCreation, dtModified As Date
            blnMrpUpload = False
            ' -- Get File Details ------------------------------------------------
            strFile = inpfileup.PostedFile.FileName
            dtCreation = IO.File.GetCreationTime(strFile)
            If IO.File.GetCreationTime(strFile) < "1-1-1900" Then
                dtCreation = Now.Date()
            Else
                dtCreation = IO.File.GetCreationTime(strFile)
            End If

            If IO.File.GetLastWriteTime(strFile) < "1-1-1900" Then
                dtModified = Now.Date()
            Else
                dtModified = IO.File.GetLastWriteTime(strFile)
            End If

            dblFileSize = inpfileup.PostedFile.ContentLength / 1024

            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then
                ErrorCode2Msg("Please specify the file to upload!")
                Exit Sub
            End If

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            If InStr("__" & Trim(LCase(strProfileFileExtn)) & "__" & Trim(LCase(strProfileFileExtn)) & "x__", "_" & Trim(LCase(strFileExtn)) & "_") < 1 Then ' <> Trim(LCase(strProfileFileExtn)) And Trim(LCase(strFileExtn)) <> Trim(LCase(strProfileFileExtn)) & "x" Then
                ErrorCode2Msg("Please specify " & strProfileFileType & " file having '" & strProfileFileExtn & "' extension.")
                Exit Sub
            End If
            '===================== Dublicate check for MRPEDI ============================================
            'If cboEDIType.SelectedValue = "MR" Then
            '    strQry = " Select * from EDIUploadFileLog where EDIFileName='" & Trim(Replace(Trim(strFileName), " '", "''")) & "'"
            '    Dataset = CommonFxn.GetData(strQry)
            '    If IsNothing(Dataset) Then
            '        ErrorCode2Msg("File already Uploaded!")
            '        Exit Sub
            '    ElseIf Dataset.Tables(0).Rows.Count > 0 Then
            '        ErrorCode2Msg("File already Uploaded!")
            '        Exit Sub
            '    End If
            'End If
            '================================ End ========================================================
            '--------------------------------------------------------------------

            '-- Save File Log ---------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            strNewID = CommonFxn.GenerateNewID("EDIUploadFileLog")
            strFileLogID = Trim(strNewID)
            strQry = " Insert Into EDIUploadFileLog ( pRowID, LocID, EDIProfileID, " & _
                " EDIFileName, EDIFileExtn, EDIFileSize, EDIFileCreationDate, EDIFileModificationDate, " & _
                " ImportDt, recDirty, recEnable, recUser, recDt ) " & _
                " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & cboProfile.SelectedValue & "', '" & Trim(Replace(Trim(strFileName), "'", "''")) & "', " & _
                " '" & Trim(Replace(Trim(strFileExtn), "'", "''")) & "', " & dblFileSize & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtCreation, intDtFormat), intDtFormat) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtModified, intDtFormat), intDtFormat) & ", " & _
                " null, 1, 1, '" & CommonFxn.User.ID & "', getdate() ) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Insert EDI Import File Log")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' -- Upload File to Server -------------------------------------------
            strFileName = strNewID & "." & strFileExtn
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDI\" & Trim(strFileName)
            Try
                inpfileup.PostedFile.SaveAs(strFile)

            Catch ex As Exception
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg(ex.Message)
                Exit Sub
            End Try

            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ErrorCode2Msg("")
            '=============================== Added By Vinay Rai 11-Desc-2015=========================
            If Trim(cboEDIType.SelectedValue) = "MR" Then
                If Not objEdiMrp.ImportExcelViaOleDB(strFile, strNewID) Or Trim(objEdiMrp.ErrorMessage) <> "" Then
                    ErrorCode2Msg(objEdiMrp.ErrorMessage)
                End If
            End If
            '============================== End =====================================================
            '' -- Move to Process Data --------------------------------------------
            If cboEDIType.SelectedValue <> "MR" Then
                strProcessOn = "on"
            Else
                blnMrpUpload = True
                strfilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/ErrorLog" & strNewID & ".xlsx"
                'strfilePath = "E:/Vinay_Working/ErrorLog" & strNewID & ".xls"
            End If
            ' --------------------------------------------------------------------

            ' -- Refresh Data ----------------------------------------------------
            FillData()
            ' --------------------------------------------------------------------
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
        Protected Sub btnRefresh_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRefresh.ServerClick
            strEDIType = Trim(Request("hddEDIType"))
            strProfileID = Trim(Request("hddProfileID"))
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDINav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('EDINAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(sAction, sObj, stransType) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkRemAdd_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE " & cboEDIType.SelectedValue & ".'); return false; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected ' + stransType + ' ?')) return false;" & vbNewLine)

            'sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID(sObj, '', 'click', '');" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            If Trim(strProcessOn) <> "" Then
                sbScript.Append("  window.open(jRootPath +'/EDI/ProcessData.aspx?FileLogID=" & strFileLogID & "&ProfileID=" & cboProfile.SelectedValue & "','_blank','toolbar=no, scrollbars, width=300, height=200');" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            If cboEDIType.SelectedValue = "MR" And blnMrpUpload Then sbScript.Append(" ViewFile(" & Chr(34) & strfilePath & Chr(34) & ")" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
