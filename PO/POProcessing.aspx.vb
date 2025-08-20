Imports C1.Web.UI.Controls.C1Menu

Namespace BuyerEaseBH
    Partial Class POProcessing
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtItem, dtPOHdr As DataTable

        Public sbPageScript, strOptionID, strStyleID, strPOTypes, strPOTypesDescr, strParamString, strUserID, strParamText, arrParamString() As String
        Public strCaptionTempPONo, strCaptionBuyerPO, strCaptionConfigPrefix, strRemoveStatus, sValue, sItemIDs As String
        Public intMode, intDtFormat, intLoadUserSelection, intItemHotStatusRule As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnAdd, blnEdit, blnDelete, blnShowCommercialInfo, IsPOApprovalEnabled, blnCanPlanOnHoliday, blnBulkUpdateTnA As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(POProcessing))

            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            strPOTypes = Trim(Request("POTypes")) : If Trim(strPOTypes) = "" Then strPOTypes = "900011"

            strParamString = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strParamText = FrontObject.FixURL(Trim(Request("ParamText")))
            intLoadUserSelection = Val(Request("LoadUserSelection"))
            sItemIDs = Trim(Request("ItemIDs"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0
            intItemHotStatusRule = Val(CommonFxn.GetValidationValue(10))

            strPOTypesDescr = POFxn.GetPOTypeDescr(strPOTypes)
            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnDelete = False '' CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnBulkUpdateTnA = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "056")

            ' ----- Set Caption String -----------------------------------------
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
            strCaptionTempPONo = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypes) = 900012, "72~31~31", "72~21~21")))
            strCaptionBuyerPO = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16"))
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0
            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            ' -- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("009ITM", strParamText)
            strStyleID = Trim(Request("hdStyleID"))
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' --------------------------------------------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtItem = FillData()
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))
            btnProcess.Visible = CommonFxn.User.IsAdmin
            ErrorCode2Msg()
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
        End Sub

        Private Sub btnProcess_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick
            POFxn.UpdateShipValue("", 0)
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildPOReportMenu()
            BuildClientSideScript()
        End Sub

        Private Sub BuildPOReportMenu()
            mnuPOReports.DisplayVisible = False
            mnuPOReports.Items.Clear()
            Dim c1MenuItem As New C1MenuItem

            ' --- Build Menu --------------------------------------------------------------
            If CommonFxn.User.ContactType < 1 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(98, "Add New PO", "javascript:AddPO()")
                mnuPOReports.Items.Add(c1MenuItem) : mnuPOReports.Items(mnuPOReports.Items.Count - 1).DisplayVisible = blnAdd
            End If

            If dtItem.Rows.Count > 0 AndAlso blnBulkUpdateTnA Then
                c1MenuItem = FrontObject.CreateC1MenuItem(99, "Generate TnA", "javascript:BulkAction(101,'Generate TnA')")
                mnuPOReports.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------------------------------------

            '' ========== Build Report Menu =============================================================================
            c1MenuItem = FrontObject.CreateC1MenuItem(0, "Reports", "")
            mnuPOReports.Items.Add(c1MenuItem)

            If (Val(strPOTypes) = 900011 And CommonFxn.GetOption("401031")) Or (Val(strPOTypes) = 900012 And CommonFxn.GetOption("302071")) Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 1, "Purchase Order Listing", "javascript:jsOpenReport('" & IIf(Val(strPOTypes) = 900012, "017PO", "017") & "','" & IIf(Val(strPOTypes) = 900012, "302071000", "401031000") & "', 0, 0, 0, 0, '" & FrontObject.FixURL(Trim(strParamString)) & "','" & FrontObject.FixURL(Trim(strParamText)) & "', '', 'hdParam', 'hdParamText') ")
            End If
            If (Val(strPOTypes) = 900011 And CommonFxn.GetOption("401032")) Or (Val(strPOTypes) = 900012 And CommonFxn.GetOption("302072")) Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 2, "Purchase Order Tracking", "javascript:jsOpenReport('" & IIf(Val(strPOTypes) = 900012, "217PO", "217") & "','" & IIf(Val(strPOTypes) = 900012, "302072000", "401032000") & "', 0, 0, 0, 0, '" & FrontObject.FixURL(Trim(strParamString)) & "','" & FrontObject.FixURL(Trim(strParamText)) & "', '', 'hdParam', 'hdParamText') ")
            End If
            If (Val(strPOTypes) = 900011 And CommonFxn.GetOption("401040")) Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 3, "Pre Production Report", "javascript:jsOpenReport('218','401040000', 0, 0, 0, 0, '" & FrontObject.FixURL(Trim(strParamString)) & "','" & FrontObject.FixURL(Trim(strParamText)) & "', '', 'hdParam', 'hdParamText') ")
            End If

            If (Val(strPOTypes) = 900011 And CommonFxn.GetOption("401035")) Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 4, "Purchase Order History", "javascript:jsOpenReport('317','401035000', 0, 0, 0, 0, '" & FrontObject.FixURL(Trim(strParamString)) & "','" & FrontObject.FixURL(Trim(strParamText)) & "', '', 'hdParam', 'hdParamText') ")
            End If

            If (Val(strPOTypes) = 900011 And CommonFxn.GetOption("401081")) Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 5, "Purchase Order Statistics", "javascript:jsOpenReport('STAT','" & strOptionID & "', 4, 0, 0, 0, '" & FrontObject.FixURL(Trim(strParamString)) & "','" & FrontObject.FixURL(Trim(strParamText)) & "', '', 'hdParam', 'hdParamText', '', '', '', '', 0, 0, 0, 'PO', 0, 1) ")
            End If
            ' -----------------------------------------------------------------------------
            mnuPOReports.Items(mnuPOReports.Items.Count - 1).DisplayVisible = mnuPOReports.Items(mnuPOReports.Items.Count - 1).Items.Count > 0
            ' ==========================================================================================================

            ' ========== Build Buld Update Menu ========================================================================


            ' --- Build Menu --------------------------------------------------------------
            If False AndAlso CommonFxn.User.ContactType < 1 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(100, "Bulk Update", "")
                mnuPOReports.Items.Add(c1MenuItem)
                If dtItem.Rows.Count > 0 Then
                    'FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 0, "Update PO CBM & Weight", "javascript:BulkAction(99,'Update CBM & Weight From Item Master into')")
                    'If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 1, "Approve Purchase Order", "javascript:BulkAction(70,'APPROVE & LOCK') ")
                    'FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 7, "Generate TnA", "javascript:BulkAction(101,'Generate TnA')")
                    'If blnHold Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 2, "Hold Purchase Order", "javascript:BulkAction(20,'HOLD') ")
                    'If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 3, "Cancel Purchase Order", "javascript:BulkAction(50,'CANCEL') ")
                    'If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 4, "Close Purchase Order", "javascript:BulkAction(65,'CLOSE')")
                    If blnDelete Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 5, "Delete Purchase Order", "javascript:BulkAction(93,'DELETE')")
                    'If (blnApprove Or blnHold) Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 6, "Rework", "javascript:BulkAction(90,'OPEN')")
                    'If (blnApprove Or blnHold) Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 10, "Upload a File...", "javascript:UploadAFileToSelectedPOs()")
                End If
            End If
            ' -----------------------------------------------------------------------------
            mnuPOReports.Items(mnuPOReports.Items.Count - 1).DisplayVisible = mnuPOReports.Items(mnuPOReports.Items.Count - 1).Items.Count > 0
            ' ==========================================================================================================

            mnuPOReports.DisplayVisible = mnuPOReports.Items.Count > 0

            mnuPOReports.ClickToOpen = CBool(CommonFxn.User.ScreenType)

        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick, btnRefresh.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData() As DataTable
            Dim strSql, sGroupBy, sWhere, strValue, strValue1, strValue2, strCommentView As String

            ' -- Load PO Item Details ------------------------------------------
            sGroupBy = "GROUP BY POItemDtl.ItemID, ISNULL(DtlItm.ItemNo, ''), ISNULL(DtlItm.ProdID, ''), " & _
                " ISNULL(DtlItm.ItemDescr,''), ISNULL(DtlItm.ImageName,''), " & _
                " ISNULL(DtlItm.BaseMatID,''), ISNULL(mm.ItemDescr,''), " & _
                " ISNULL(DtlItm.ItemBriefDescr,''), ISNULL(genTheme.MainDescr,''), ISNULL(GenSeason.MainDescr, '') "

            strSql = "SELECT POItemDtl.ItemID, ISNULL(DtlItm.ItemNo, '') As ItemNo, ISNULL(DtlItm.ProdID, '') as ProdID, " & _
                " MAX(ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ConfirmDelDt,POItemHdr.DeliveryDt))) As LatestDeliveryDt, " & _
                " ISNULL(DtlItm.ItemDescr,'') AS Particulars, ISNULL(DtlItm.ImageName,'') As ItemImageName, " & _
                " ISNULL(DtlItm.BaseMatID,'') As BaseMatID, ISNULL(mm.ItemDescr,'') As BaseMatDescr, " & _
                " ISNULL(DtlItm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(genTheme.MainDescr,'') As Theme, ISNULL(GenSeason.MainDescr, '') as SeasonDescr " & _
                " FROM POItemDtl " & _
                " INNER JOIN POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " " & _
                " INNER JOIN ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID " & _
                " INNER Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " INNER Join AssoHeader ven on ven.pRowID = POHdr.VendorID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " LEFT JOIN GenMst genTheme On genTheme.pGenRowID = DtlItm.ThemeID And genTheme.GenID = '007' " & _
                " LEFT JOIN GenMst GenSeason On GenSeason.pGenRowID = DtlItm.SeasonID " & _
                " LEFT JOIN vwMaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                " WHERE 1=1 AND ISNULL(POHdr.MRTeam,'') <> '' "
            ' ------------------------------------------------------------------
            If Trim(sItemIDs) <> "" Then strSql &= " And POItemDtl.ItemID in ('" & Replace(Trim(sItemIDs), ",", "','") & "') "
            ' == Apply Filter ================================================================================================

            ' -- Associate Login -------------------------------------
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            ' --------------------------------------------------------

            ' -- PO Types --------------------------------------------
            If Val(arrParamString(22)) > 0 Then
                If Val(arrParamString(22)) < 20 Then
                    strSql &= " And Convert(int, POHdr.POType) < 20 "
                Else : strSql &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
                End If
            End If
            If Val(strPOTypes) = 900012 Then
                strSql &= " And Convert(int, POHdr.POType) > 50 "
                If Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then
                    strSql &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("POTypes")) & ") "
                End If
            Else
                strSql &= " And Convert(int, POHdr.POType) < 50 "
                If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
                    strSql &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
                End If
            End If
            ' -- End - PO Types --------------------------------------

            ' -- Company ---------------------------------------------
            If Trim(arrParamString(23)) <> "" Then strSql &= " And POHdr.CompanyID = '" & Trim(arrParamString(23)) & "' "
            ' -- End - Company ---------------------------------------

            ' -- Period ----------------------------------------------
            If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
                sWhere = ""
                Select Case Val(arrParamString(24))
                    Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                        sWhere = IIf(Val(arrParamString(24)) = 99, "POHdr.recAddDt", IIf(Val(arrParamString(24)) = 98, "POHdr.recDt", IIf(Val(arrParamString(24)) = 2, "ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)", "POHdr.ReciptDate")))

                    Case 82, 87                 ' 82 - PI Sent ON; 87 - LC Receipt ON
                        sWhere = IIf(Val(arrParamString(24)) = 87, "POHdr.LCReceivedON", "POHdr.PISentON")

                    Case 11, 12, 13, 14, 15, 17, 18, 19         ' 11 - Delivery Date; 12 - Confirmed for; 13 - Ex-Factory; 14 - Ext. Delivery Date; 15 - Latest Delivery Date; 17-ETD; 18-Shipment Target; 19-Ship Date
                        sWhere = IIf(Val(arrParamString(24)) = 19, "POItemHdr.ShipDt", IIf(Val(arrParamString(24)) = 18, "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)", IIf(Val(arrParamString(24)) = 17, "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))", IIf(Val(arrParamString(24)) = 15, "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))", IIf(Val(arrParamString(24)) = 14, "POItemHdr.ExtendedDt", IIf(Val(arrParamString(24)) = 13, "POItemHdr.ExFactory", IIf(Val(arrParamString(24)) = 12, "POItemHdr.ConfirmDelDt", "POItemHdr.DeliveryDt")))))))

                    Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                        sWhere = IIf(Val(arrParamString(24)) = 26, "POItemDtl.StartDt", IIf(Val(arrParamString(24)) = 27, "POItemDtl.EndDt", "POItemDtl.TnAAddDt"))

                    Case 16                     ' 16 - Shipment Planned for
                        strSql &= " And POItemHdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                            "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                            "   Where vslItm.POItemHdrRowID = POItemHdr.pRowID "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                        strSql &= "   ) "

                    Case 30, 31, 32, 33, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                        strValue = "" : strValue1 = ""
                        If Val(arrParamString(24)) < 50 Then
                            strValue = "POTnA.EstimatedDt"
                            strValue1 &= " And POTnA.ActualDt is null "
                        Else
                            strValue = "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)"
                        End If

                        If InStr("--30--50--", Val(arrParamString(24))) > 0 Then
                            strValue1 &= FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111))
                        ElseIf InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000001' "
                        ElseIf InStr("--32--52--", Val(arrParamString(24))) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000002' "
                        ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000003' "
                        End If

                        strSql &= " And POItemDtl.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                            "   Where POTnA.POItemDtlRowID = POItemDtl.pRowID "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                        strSql &= "       " & strValue1 & " ) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                If Trim(sWhere) <> "" AndAlso Trim(arrParamString(2)) <> "" Then strSql &= " And " & sWhere & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                If Trim(sWhere) <> "" AndAlso Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, " & sWhere & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            End If
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strSql &= " AND POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(26))
                Case 0                  ' 0 - Open or On Hold
                    strSql &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "
                Case 11                  ' 11 - Open Only
                    strSql &= " And Convert(int,POHdr.Status) in (0,70) And Convert(int,POItemHdr.Status) in (0)  "
                Case 20                 ' 20 - Hold
                    strSql &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POItemHdr.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
                Case 10                 ' 10 - Pending to Approve
                    If IsPOApprovalEnabled Then strSql &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POItemHdr.Status,0) in (0,20) ) "
                Case 70                 ' 70 - Approved
                    If IsPOApprovalEnabled Then strSql &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POItemHdr.Status,0) in (0,20) ) "

                Case 50                  ' 50 - Cancelled
                    strSql &= " And ((POHdr.Status = '50' And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "
                Case 65                  ' 65 - Closed
                    strSql &= " And ( (POHdr.Status = '65' And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "

                Case 95                  ' 95 - Open POos
                    strSql &= " And Convert(int,POHdr.Status) in (0) "
                Case 96                  ' 96 - Not Cancelled
                    strSql &= " And Convert(int,POHdr.Status) not in (50) AND ISNULL(POItemHdr.Status,0) not in (50) "
                Case 97                  ' 97 - Balance to Ship
                    strSql &= " And Convert(int,POHdr.Status) in (0,20,70) AND ISNULL(POItemHdr.Status,0) in (0,20) AND ISNULL(POItemHdr.Qty,0) > ISNULL(POItemHdr.ShippedQty,0) "
                Case 98                  ' 98 - Business (Open, Shipped, Hold), i.e., Shipped + Balance to Ship > 0
                    strSql &= " And ( ISNULL(POItemHdr.ShippedQty,0) > 0 " & _
                        "                   Or ( " & _
                        "                           Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20) " & _
                        "                               And ISNULL(POItemHdr.Qty,0) >= ISNULL(POItemHdr.ShippedQty,0) " & _
                        "                       ) " & _
                        "           ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------


            ' -- Order Action ----------------------------------------
            Select Case Val(arrParamString(27))
                Case 81, 82                 ' 81 - PI Not Sent; 82 - PI Sent
                    strSql &= " And POHdr.PISentOn is " & IIf(Val(arrParamString(27)) = 82, "not", "") & " Null "
                Case 86, 87                 ' 86 - LC not Received; 87 - LC Received
                    strSql &= " And POHdr.LCReceivedOn is " & IIf(Val(arrParamString(27)) = 87, "not", "") & " Null "
                Case 85                     ' 85 - PI Sent, but LC not Received
                    strSql &= " AND ISNULL(POHdr.LCNotRequired,0) < 1 AND POHdr.PISentOn IS NOT NULL AND POHdr.LCReceivedOn IS NULL "

                Case 80        ' 80 - Less Shipment Days Allowed
                    strSql &= " And DtlItm.ProdID in (Select GenProd.pGenRowID From  GenMst GenProd " & _
                        "   INNER Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(DtlItm.TnAID,ISNULL(Cust.WorkFlowID,GenProd.ChrVal2)) " & _
                        "   Where GenProd.pGenRowID = DtlItm.ProdID " & _
                        "      AND POItemDtl.StartDt is not null AND POItemDtl.EndDt is not null " & _
                        "      AND ISNULL(DateDiff(d, POItemDtl.StartDt, POItemDtl.EndDt),0) > 0 " & _
                        "      AND ISNULL(DateDiff(d, POItemDtl.StartDt, POItemDtl.EndDt),0) < ISNULL(TnAMst.CalenderDays,0) " & _
                        "   ) "

                Case 44                  ' 44 - POs not Confirmed
                    strSql &= " And POItemHdr.ConfirmDelDt is Null "

                Case 41, 42              ' 41 - T & A not made; 42 - Me as Owner
                    strSql &= " And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) "
                    If Val(arrParamString(27)) = 42 Then strSql &= " And " & POFxn.GetUserInPOTeamCount(Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " > 0 "

                Case 36, 37              ' 36 - T&A is planned beyond End Date; 37 - T&A is planned beyond Latest Delivery Date
                    strValue = IIf(Val(arrParamString(27)) = 37, "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)", "POItemDtl.EndDt")
                    strSql &= " And POItemDtl.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "   Where POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "      AND POTnA.PlanDt is not null AND DATEDIFF(dd, " & strValue & ", POTnA.PlanDt) > 0 " & _
                        "   ) "

                Case 46, 47              ' 46 - POs having Material missing; 47 -POs having Less Material defined
                    strSql &= " And DtlItm.ProdID in (Select GenProd.pGenRowID From GenMst GenProd " & _
                        "   Where GenProd.pGenRowID = DtlItm.ProdID " & _
                        "       And (Select Count(*) From ItemCostsheet itmBOM Where itmBOM.ItemID = DtlItm.pRowID And itmBOM.ComponentType = 1) " & _
                        "            < " & IIf(Val(arrParamString(27)) = 47, "ISNULL(GenProd.numVal5,0)", "1") & " " & _
                        "   ) "

                Case 88                         ' 88 - PO Received after Work has started for the Item
                    strSql &= " And POItemDtl.ItemID IN ( " & _
                        "           			Select POItemDtlOther.ItemID " & _
                        "           			From POTnA POTnAOther " & _
                        "           			Inner Join POItemDtl POItemDtlOther on POItemDtlOther.pRowID = POTnAOther.POItemDtlRowID " & _
                        "           			Inner Join POItemHdr POItemHdrOther on POItemHdrOther.pRowID = POItemDtlOther.POItemHdrID " & _
                        "           			Inner Join POHdr POHdrOther on POHdrOther.pRowID = POItemHdrOther.POID " & _
                        "                               Where ISNULL(POTnAOther.ActualDt, POTnAOther.StartActualDt) Is Not null " & _
                        "           				AND DATEDIFF(dd, ISNULL(POTnAOther.ActualDt,POTnAOther.StartActualDt), POHdr.recAddDt) > 0 " & _
                        "           				And POItemDtlOther.ItemID = POItemDtl.ItemID " & _
                        "           				And ISNULL(POHdrOther.CustomerID,'') = ISNULL(POHdr.CustomerID,'') " & _
                        "           				And ISNULL(POHdrOther.VendorID,'') = ISNULL(POHdr.VendorID,'') " & _
                        "           				And ISNULL(POHdrOther.SeasonID,'') = ISNULL(POHdr.SeasonID,'') " & _
                        "           				AND POHdrOther.pRowID <> POHdr.pRowID " & _
                        "           ) "

                Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                    strCommentView = " Select cp1.pRowID From Comment cp1 " & _
                        " Where cp1.ContextType = '51' AND cp1.ContextID = POHdr.pRowID " & _
                        " UNION " & _
                        " Select cp2.pRowID From Comment cp2 " & _
                        " Where cp2.ContextType = '52' AND cp2.ContextID = POItemHdr.pRowID " & _
                        " UNION " & _
                        " Select cp3.pRowID From Comment cp3 " & _
                        " Inner Join POTnA on POTnA.pRowID = cp3.ContextID " & _
                        " Where cp3.ContextType = '41' AND POTnA.POItemDtlRowID = POItemDtl.pRowID "

                    strSql &= " And (Select Count(*) FROM (" & strCommentView & ") c1 " & _
                        "               Where 1=1 "
                    If Val(arrParamString(27)) = 31 Then
                        strSql &= " /* Comment Not Read by User */ " & _
                            " And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                            "                           Where cl1.CommentHdrID = c1.pRowID " & _
                            "                               And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                            " /* Comment have No Attention or Me as Attention */ " & _
                            " And ( " & _
                            " 	        ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
                            "       OR " & _
                            " 	        ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & CommonFxn.User.ID & "') ) " & _
                            "      ) "
                    End If
                    strSql &= "           ) > 0 "

                Case 51, 52, 53, 56                     ' 50 - Any Activity; 51 - Inline; 52 - Mid; 53 - Final; 56 - Activity Not done
                    If InStr("--31--51--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                    ElseIf InStr("--32--52--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                    ElseIf InStr("--33--53--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                    Else
                        strValue1 = FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111))
                    End If

                    strSql &= " And POItemDtl.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "   Where POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActualDt is null " & _
                        "       " & strValue1 & " " & _
                        "   ) "
                Case 60                                ' 60 - PO Ready for Invoicing
                    strSql &= " And POHdr.pRowID in (Select tbl.POID " & _
                        "           From (" & POFxn.GetShippablePOView(False, True) & ") tbl " & _
                        "           Where  tbl.POID = POHdr.pRowID) "

                Case 61, 62, 63, 66                    ' 61 - Invoice not made; 62 - Invoice made, but MR Approval pending; 63 - Invoice not Ready; 66 - Invoice Ready, but not Loaded
                    strValue = "" : strValue1 = ""
                    If Val(arrParamString(27)) = 62 Then            ' 62 - Invoice made, but MR Approval pending
                        strValue = " And inv.MRApproval is null "
                    ElseIf Val(arrParamString(27)) = 63 Then        ' 63 - Invoice not Ready
                        strValue = " And invH.Status <> '20' "
                    ElseIf Val(arrParamString(27)) = 66 Then        ' 66 - Invoice Ready, but not Loaded 
                        strValue = " And invH.Status = '20' And invH.AWBNo is null "
                    End If
                    strSql &= " And POItemHdr.pRowID " & IIf(Val(arrParamString(27)) = 61, "not", "") & " in " & _
                        "               ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                        "                       Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status <> '50' " & _
                        "                       Where inv.POItemHdrID = POItemHdr.pRowID " & strValue & " " & _
                        "               ) "

                Case 81, 82, 83                    ' 81 - Goods not received; 82 - Goods received, but QC pending; 83 - Goods received and QC done

                Case 71, 79             ' 71 - Invoice Loaded, but not Shipped; 79 - Invoice Shipped
                    strSql &= " And POItemHdr.pRowID in " & _
                        "               ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                        "                       Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status = '20' " & _
                        "                       Inner Join VesselAWBDtl awb on awb.pRowID = invH.AWBNo " & _
                        "                       Inner Join VesselHeader vsl on vsl.pRowID = awb.VesselHdrID " & _
                        "                       Where inv.POItemHdrID = POItemHdr.pRowID " & _
                        "                               And vsl.ActETD is " & IIf(Val(arrParamString(27)) = 79, "not", "") & " null " & _
                        "               ) "

                Case 78        ' 78 - Intial Consolidation not done
                    strSql &= " And POItemHdr.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "                   Where vslItm.POItemHdrRowID = POItemHdr.pRowID) "

                Case 90, 91, 92, 93, 94, 95        ' T & A Can Not Generate (90 - All; 91 - Team(s) is missing; 92 - ConfirmDelDt is missing; 93 - ExFactory is missing; 94 - Production Route is missing; 95 - Material is missing )
                    strSql &= " AND ISNULL(dbo.GetPOTnAMessage(POItemDtl.pRowID, " & (Val(arrParamString(27)) - 90) & "),'') <> '' "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- Color Code ------------------------------------------
            If Val(arrParamString(28)) > 0 Then strSql &= " And POHdr.ColorID = " & (Val(arrParamString(28)) - 1) & " "
            ' -- End - Color Code ------------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(29)) <> "" Then strSql &= " And POHdr.POLevelID = '" & Trim(arrParamString(29)) & "' "
            ' -- End - PO Level --------------------------------------

            ' -- Item - New / Repeat ---------------------------------
            If Val(arrParamString(31)) > 0 Then
                strSql &= " And (Case When POItemHdr.ItemRepeat is not null Then POItemHdr.ItemRepeat Else dbo.IsSKURepeat(POItemHdr.pRowID) End) " & IIf(Val(arrParamString(31)) = 1, " < 1", " > 0") & " "
            End If
            ' -- End - Item - New / Repeat ---------------------------

            ' -- Item Visibility -------------------------------------
            If Val(arrParamString(33)) > 0 Then strSql &= " And POItemHdr.HotStatus = " & (Val(arrParamString(33)) - 1) & " "
            ' -- End - Item Visibility -------------------------------

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" OrElse (Trim(arrParamString(46)) <> "" AndAlso Val(arrParamString(30)) = 0) Then
                strValue = Trim(txtSearch.Value) : If Trim(strValue) = "" Then strValue = Trim(arrParamString(46))
                strSql &= " And (POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    "   Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POHdr.FileNumber like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   " & _
                    "   OR POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.IntroCode like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.IntroCode2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.ItemBriefDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    " ) "
            End If
            ' -- End - Quick Search ----------------------------------

            ' -- PO Search -------------------------------------------
            If Trim(arrParamString(47)) <> "" OrElse (Trim(arrParamString(46)) <> "" AndAlso Val(arrParamString(30)) = 11) Then
                strValue = Trim(arrParamString(47)) : If Trim(strValue) = "" Then strValue = Trim(arrParamString(46))
                strSql &= " And (POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    "   Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POHdr.FileNumber like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            ' -- End - PO Search -------------------------------------

            ' -- Item Search -----------------------------------------
            If Trim(arrParamString(48)) <> "" OrElse (Trim(arrParamString(46)) <> "" AndAlso Val(arrParamString(30)) = 21) Then
                strValue = Trim(arrParamString(48)) : If Trim(strValue) = "" Then strValue = Trim(arrParamString(46))
                strSql &= " And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.IntroCode like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.IntroCode2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.ItemBriefDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or DtlItm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    " ) "
            End If
            ' -- End - Item Search -----------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            If Val(strPOTypes) = 900012 Then            ' Company; ____; ____; ____
                strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CompanyID", Trim(arrParamString(81)))
            Else                                        ' Customer; Buyer; Department; Customer Country
                strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
                strSql &= FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
                strSql &= FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
                strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                    " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")
            End If

            ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

            ' Product Category
            strSql &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(89)), "DtlItm.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where gdProd.pGenRowID = DtlItm.ProdID ##WHERE## )")

            ' Product Sub Category
            strSql &= FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", Trim(arrParamString(90)), "DtlItm.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
                " Where gdProd.pGenRowID = DtlItm.ProdID ##WHERE## )")

            ' Product
            strSql &= FrontObject.GetMultiSelectionHelp("DtlItm.ProdID", Trim(arrParamString(91)))

            ' Team; MR; QR; LR; QPA
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(92)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(93)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(94)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(95)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(96)))

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(97)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(98)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(99)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(100)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(101)))

            ' Base Material Category
            strSql &= FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(102)), "DtlItm.pRowID in (Select im.ItemID From vwItemMstMaterials im " & _
                " Inner Join MaterialMst mm On mm.pRowID = im.MaterialID " & _
                " Where im.ItemID = DtlItm.pRowID ##WHERE## )")

            ' Base Material
            strSql &= FrontObject.GetMultiSelectionHelp("im.MaterialID", Trim(arrParamString(103)), "DtlItm.pRowID in (Select im.ItemID From vwItemMstMaterials im " & _
                " Where im.ItemID = DtlItm.pRowID ##WHERE## )")

            ' Production Route; Composition; Quota Category, Theme, Size Group
            strSql &= FrontObject.GetMultiSelectionHelp("DtlItm.TnAID", Trim(arrParamString(104)))
            strSql &= FrontObject.GetMultiSelectionHelp("DtlItm.ComposID", Trim(arrParamString(105)))
            strSql &= FrontObject.GetMultiSelectionHelp("DtlItm.QCatgID", Trim(arrParamString(106)))
            strSql &= FrontObject.GetMultiSelectionHelp("DtlItm.ThemeID", Trim(arrParamString(113)))
            strSql &= FrontObject.GetMultiSelectionHelp("ISNULL(POItemHdr.SizeGroupID, DtlItm.SizeGroupID)", Trim(arrParamString(114)))

            ' Ship Via; Port of Loading; Port of Discharge
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", Trim(arrParamString(107)))
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(108)))
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(109)))

            ' Project Name
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(110)))

            ' Activity
            strValue2 = " POItemDtl.pRowID in (SELECT POTnA.POItemDtlRowID FROM POTnA " & _
                " WHERE POTnA.POItemDtlRowID = POItemDtl.pRowID ##WHERE##) "
            strSql &= FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111), strValue2)

            ' Team Co-Ordinator
            strSql &= FrontObject.GetMultiSelectionHelp("Team.CoUserID", arrParamString(112))

            ' Responsibility
            strValue2 = " POItemDtl.pRowID in (SELECT POTnA.POItemDtlRowID FROM POTnA " & _
                " INNER JOIN SubTeamHeader res ON res.pRowID = POTnA.SubTeamID " & _
                " WHERE POTnA.POItemDtlRowID = POItemDtl.pRowID ##WHERE##) "
            strSql &= FrontObject.GetMultiSelectionHelp("res.HeadUserID", Trim(arrParamString(115)), strValue2)

            ' Season + Part
            strSql &= FrontObject.GetMultiSelectionHelp("ISNULL(POHdr.SeasonID, DtlItm.SeasonID) + ')SI(' + ISNULL(DtlItm.IntroCode2,'')", Trim(arrParamString(116)))
            ' -- End - Selection Criteria ----------------------------            
            ' ================================================================================================================

            ' -- Group BY ------------------------------------------------------
            strSql &= sGroupBy
            ' ------------------------------------------------------------------

            ' -- Paging --------------------------------------------------------
            strSql = " WITH ROW_TABLE AS ( " & _
                "           SELECT v.*, ROW_NUMBER() OVER(ORDER BY v.LatestDeliveryDt Desc, v.ItemID) AS RowNumber " & _
                "           FROM ( " & strSql & ") v " & _
                "   )" & _
                " SELECT *, (SELECT Count(*) FROM ROW_TABLE) As TotalRecords FROM ROW_TABLE " & _
                " WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
                "     AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
                " ORDER BY RowNumber /* LatestDeliveryDt Desc, ItemID */ "
            ' ------------------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) OrElse Dataset.Tables.Count < 1 Then Return Nothing
            FillData = Dataset.Tables(0)

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If Dataset.Tables(0).Rows.Count > 0 Then intTotalPages = Val(Dataset.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Function

        Public Sub FillGrid()
            If IsNothing(dtItem) OrElse dtItem.Rows.Count < 1 Then Exit Sub

            Dim strSql, strValue, strValue1, strValue2, strTnAMsg, strAnchorItem, strAnchorPOEntry, strAnchorPOItem, strPORowID, strToolTip As String
            Dim strPORef, strItemRef, strItemBody As String
            Dim j, iLoop, iVal, iVal2, iRow, iPOTypeID, intExporterMode, intPOGenerateTnA, intAllCommentCount, intUnreadCommentCount, iCheckbox As Integer
            Dim blnPO, blnShowCustomer, blnShowVendor, blnPORepeat, blnGenerateTnA As Boolean
            Dim dRow(), dRow0() As DataRow

            iCheckbox = 0
            ' -- Parse PO Type --------------------------------------------------------
            blnPO = (Val(strPOTypes) = 900012)
            ' -------------------------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")

            ' Item
            Response.Write("<td colspan='9' id='tdItemDescr' name='tdItemDescr' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderRightWhite BorderBottomWhite BorderTopSilver'>Item Details</td>")

            ' PO
            Response.Write("<td nowrap colspan='11' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTopSilver'>PO Details</td>")
            Response.Write("<td nowrap colspan='" & IIf(blnBulkUpdateTnA, 7, 6) & "' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTopSilver'>Deliveries</td>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderRightSilver BorderBottomWhite BorderTopSilver'>Team Details</td>")
            If blnDelete Then
                Response.Write("<td rowspan='2' valign=middle align=center class='silver Bold XXSmall BorderLeftWhite BorderRightSilver BorderTopSilver'>Select")
                Response.Write("<br /><input type='checkbox' name='chkSelectAll' id='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdRowCount',true) />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")


            ' Row 2
            Response.Write("<tr>")
            ' Item 
            Response.Write("<td align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~11~11")) & "</td>")
            Response.Write("<td align='center' colspan='2' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Particulars</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "</td>")
            Response.Write("<td colspan='4' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
            ' Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Season</td>")

            ' PO
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & strCaptionBuyerPO & " No.")
            Response.Write("<td align='center' valign='middle' colspan='5' class='silver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
            Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value=''/>")
            Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value=''/>")
            Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value=''/>")
            Response.Write("</td>")

            ' Order Qty
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Order<br/>Qty</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & IIf(blnPO, "Company", "Customer") & "</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & IIf(intExporterMode = 2, "Company", "Vendor") & "</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Season</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Order<br/>Type</td>")

            ' Deliveries
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Port of<br />Discharge</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Ship<br />Via</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & IIf(blnShowCommercialInfo, "22", "23"))) & "</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "</td>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>T &amp; A")
            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_toolbox.gif"
            strValue2 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/PO/POWizardPrompt.aspx?OptionID=" & strOptionID & "&EntryMode=56&ReturnField=hdDefaultPOTnADates&PostActionButton=btnDefaultPOTnADates"
            strValue2 = "jsC1Window_Show(" & Chr(34) & strValue2 & Chr(34) & ", " & Chr(34) & "Select T n A Dates" & Chr(34) & ", 1, false, false, 360, 300);"
            Response.Write("&nbsp;<img style='cursor: pointer' alt='Select Start & End Dates' src='" & strValue1 & "' onclick='" & strValue2 & "' />")
            Response.Write("<input type='hidden' id='hdDefaultPOTnADates' name='hdDefaultPOTnADates' value'' />")
            Response.Write("<input type='button' id='btnDefaultPOTnADates' name='btnDefaultPOTnADates' onclick='jsSelectDefaultPOTnADates()' class='InputNoButtonBorder' style='width:0px;height:0px;visibility:hidden;' />")
            Response.Write("</td>")

            If blnBulkUpdateTnA Then
                'If intPOMode = 0 Then
                Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                Response.Write("<br /><input type='checkbox' name='chkGenerateTnASelectAll' id='chkGenerateTnASelectAll' value='1'  onclick=SetArrayNValueByID('chkGenerateTnASelect','chk',this.checked,'hdCheckBoxCountGenerateTnA',true) />")
                Response.Write("</td>")
                'End If
            End If

            ' Team
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>MR</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>QR</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            strItemRef = "" : iRow = 0 : intPOGenerateTnA = 0
            blnShowCustomer = True : blnShowVendor = True
            For j = 0 To dtItem.Rows.Count - 1

                ' -- Load PO Item Details ------------------------------------------
                strSql = " SELECT POHdr.pRowID, CONVERT(int, POHdr.POType) As POTypeID, POHdr.IIPONo, POHdr.ReciptDate, POHdr.Status As POStatus, " & _
                    " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                    " POHdr.BuyerPODt, POHdr.VendorIssueDt, " & _
                    " " & _
                    " POHdr.recAddDt As TnAGenerate_POEntryDt, getdate() As TnAGenerate_SystemDt, " & _
                    " ISNULL(POHdr.ReciptDate,POHdr.recAddDt) As TnAGenerate_POReceiptDt, " & _
                    " ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate,POHdr.recAddDt)) As TnAGenerate_BuyerPODt, " & _
                    " " & _
                    " POHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                    " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                    " ISNULL(POHdr.DeptID,'') As CustomerDepartmentID, ISNULL(GenDept.MainDescr,'') as CustomerDepartment, " & _
                    " POHdr.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                    " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                    " ISNULL(POHdr.MerchID,'') As MerchendiserID, ISNULL(Mer.DisplayName,'') as Merchendiser, " & _
                    " ISNULL(POHdr.TeamID, '') as TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, ISNULL(teamCo.UserName,'') as Coordinator, " & _
                    " ISNULL(POHdr.MRTeam, '') as MRTeam, ISNULL(umMR.UserName,'') as MR,  " & _
                    " ISNULL(POHdr.QRID, '') as QRID, ISNULL(umQR.UserName,'') as QR, " & _
                    " ISNULL(POHdr.LRID, '') as LRID, ISNULL(umLR.UserName,'') as LR, " & _
                    " ISNULL(POHdr.QPAID, '') as QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
                    " ISNULL(GenPOLvl.MainDescr,'') as POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr," & _
                    " POHdr.OrderType, " & _
                    " ISNULL(GenC.MainDescr,'') as CurrencyDescr, ISNULL(GenP.MainDescr,'') as PriceTermDescr, " & _
                    " ISNULL(GenPay.MainDescr, '') as PaymentDescr, ISNULL(GenSea.MainDescr, '') as SeasonDescr, " & _
                    " ISNULL(POHdr.ShipmentTerms,'') as ShipmentTerms, ISNULL(GenS.MainDescr,'') as ShipModeDescr, " & _
                    " ISNULL(POHdr.POCancelReasonID, '') as POCancelReasonID, " & _
                    " ISNULL(gdItemCancelReason.MainDescr, POHdr.POCancelReasonDescr) as POCancelReasonDescr, " & _
                    " POHdr.ColorID, "

                strSql &= " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode, "
                strSql &= " " & POFxn.GetUserInPOTeamCount("0,5") & " As IsCoordinator, "
                strSql &= " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, "

                strSql &= " (Select Count(*) from Enclosures e1 Where e1.ContextType = '51' And e1.ContextID = POHdr.pRowID) As POEnclCount, " & _
                    " ISNULL(um.UserName,'') As recUserName,  " & _
                    " " & _
                    " Hdr.pRowID As POItemHdrID, ISNULL(Hdr.ItemID,'') as SetItemID, " & _
                    " ISNULL(Hdr.ItemSet,'') As ItemSet, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.CustomerItemRef2,'') As CustomerItemRef2, " & _
                    " ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, " & _
                    " ISNULL(Hdr.Qty,0) As Qty, " & _
                    " Hdr.DeliveryDt, Hdr.ConfirmDelDt, Hdr.ShipTargetDt, " & _
                    " Hdr.ExFactory, Hdr.ExtendedDt, Hdr.InStoreDate, Hdr.InDCDate, " & _
                    " ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt)) As LatestDeliveryDt, " & _
                    " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt))) As ETD, " & _
                    " " & _
                    " Hdr.DeliveryDt As TnAGenerate_21_DeliveryDt, " & _
                    " ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt) As TnAGenerate_22_ConfirmDelDt, " & _
                    " ISNULL(Hdr.ShipTargetDt,ISNULL(Hdr.ETD,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt))) As TnAGenerate_23_ShipTargetDt, " & _
                    " ISNULL(Hdr.ETD,ISNULL(Hdr.ShipTargetDt,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt))) As TnAGenerate_25_ETD, " & _
                    " ISNULL(Hdr.ExFactory,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt)) As TnAGenerate_23_ExFactoryDt, " & _
                    " " & _
                    " ISNULL(shp.MainDescr,'') As ShipmentTerm, ISNULL(gdShipVia.MainDescr, '') As ShipVia, " & _
                    " ISNULL(gdLoading.MainDescr, '') as PortofLoading, " & _
                    " ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, ISNULL(Hdr.Destination,'') As Destination, " & _
                    " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = Hdr.pRowID) As NoOfExtension, " & _
                    " (Select Count(*) from Enclosures e1 Where e1.ContextType = '52' And e1.ContextID = Hdr.pRowID) As POItemEnclCount, " & _
                    " 0 as RemoveFlag, " & _
                    " SetItemNo = (Case When Hdr.SRID is Null then ISNULL(Itm.ItemNo, '') Else ISNULL(ItemM.ItemNo,'') End), " & _
                    " ISNULL(Itm.ProdID, '') as ProdID, ISNULL(Itm.TnAID, '') as SetTnaID, " & _
                    " " & _
                    " Dtl.pRowID as POItemDtlID, ISNULL(Dtl.QtySet,0) as QtySet, " & _
                    " ItemNo = (Case When Hdr.SRID is Null then ISNULL(DtlItm.ItemNo,'') Else ISNULL(ItemM.ItemNo,'') End),  " & _
                    " ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) as TnaID, " & _
                    " ISNULL(Dtl.QCQty, 0) as QCQty, Dtl.StartDt, Dtl.EndDt, ISNULL(Hdr.Status,0) as POItemStatus, " & _
                    " ISNULL(Hdr.ColorID,'') As SetColorID, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                    " ISNULL(Dtl.ColorID,'') As SubColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                    " ISNULL(Hdr.POItemCancelReasonID, '') as POItemCancelReasonID, " & _
                    " ISNULL(gdItemCancelReason.MainDescr, ISNULL(Hdr.POItemCancelReasonDescr,'')) as POItemCancelReasonDescr, " & _
                    " ISNULL(Hdr.HotStatus,0) As HotStatus, ISNULL(Itm.ItemBriefDescr,'') As ItemBriefDescr, " & _
                    " [dbo].[POTnAWorkStatusEx](Dtl.pRowID,0) As TnAWorkStarted, " & _
                    " ISNULL(dbo.GetPOTnAMessage(Dtl.pRowID, 0),'') As POTnAMessage " & _
                    " FROM POHdr " & _
                    " INNER JOIN POItemHdr Hdr on POHdr.pRowID = Hdr.POID " & _
                    " INNER JOIN POItemDtl Dtl  On Dtl.POItemHdrID = Hdr.pRowID " & _
                    " INNER JOIN AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                    " INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                    " INNER JOIN ItemMst Itm On Itm.pRowID = Hdr.ItemID  " & _
                    " INNER JOIN ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID  " & _
                    " LEFT JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                    " LEFT JOIN AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                    " LEFT JOIN AssoDepartment aDept On aDept.pRowID = POHdr.DeptID " & _
                    " LEFT JOIN GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
                    " LEFT JOIN AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                    " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                    " LEFT JOIN UserMaster teamCO On teamCO.pUserID = team.CoUserID " & _
                    " LEFT JOIN SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                    " LEFT JOIN SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                    " LEFT JOIN SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                    " LEFT JOIN SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                    " LEFT JOIN gdProduct gdProd On gdProd.pGenRowID = DtlItm.ProdID " & _
                    " LEFT JOIN SampleRqstHdr SmplR on SmplR.pRowID = Hdr.SRID " & _
                    " LEFT JOIN ItemMst ItemM on ItemM.pRowID = SmplR.ItemID " & _
                    " LEFT JOIN gdProduct gdProduct On gdProduct.pGenRowID = Itm.ProdID " & _
                    " LEFT JOIN GenMst GenPOLvl On GenPOLvl.pGenRowID = POHdr.POLevelID " & _
                    " LEFT JOIN GenMst GenPrjName On GenPrjName.pGenRowID = POHdr.ProjectName " & _
                    " LEFT JOIN GenMst GenPOCatg On GenPOCatg.pGenRowID = POHdr.POCatgID " & _
                    " LEFT JOIN GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                    " LEFT JOIN GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                    " LEFT JOIN GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                    " LEFT JOIN GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                    " LEFT JOIN GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                    " LEFT JOIN UserMaster um On um.pUserID = POHdr.recUser " & _
                    " LEFT JOIN GenMst gdPOCancelReason On gdPOCancelReason.GenID = '345' And gdPOCancelReason.pGenRowID = POHdr.POCancelReasonID " & _
                    " LEFT JOIN GenMst shp On shp.pGenRowID = POHdr.ShipmentTerms " & _
                    " LEFT JOIN GenMst gdShipVia On gdShipVia.pGenRowID = Hdr.ShipModeID " & _
                    " LEFT JOIN GenMst gdLoading On gdLoading.pGenRowID = Hdr.PortofLoadingID " & _
                    " LEFT JOIN GenMst gdDischarge On gdDischarge.pGenRowID = Hdr.PortofDischargeID " & _
                    " LEFT JOIN GenMst gdUnitID On gdUnitID.pGenRowID = Hdr.UnitID  " & _
                    " LEFT JOIN GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
                    " LEFT JOIN GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                    " LEFT JOIN GenMst gdItemCancelReason On gdItemCancelReason.GenID = '345' And gdItemCancelReason.pGenRowID = Hdr.POItemCancelReasonID " & _
                    " WHERE Dtl.ItemID = '" & Trim(dtItem.Rows(j).Item("ItemID")) & "' " & _
                    " ORDER BY POHdr.pRowID, Hdr.pRowID, Dtl.pRowID "
                ' ------------------------------------------------------------------
                Dataset = CommonFxn.GetData(strSql)
                dtPOHdr = Dataset.Tables(0)

                strItemBody = ""
                strPORowID = "" : blnPORepeat = False
                If dtPOHdr.Rows.Count < 1 Then Continue For 'No Record Exits Error
                For iLoop = 0 To Math.Max(1, dtPOHdr.Rows.Count) - 1
                    blnPORepeat = (Trim(dtPOHdr.Rows(iLoop).Item("pRowID")) = Trim(strPORowID))
                    strPORowID = Trim(dtPOHdr.Rows(iLoop).Item("pRowID"))
                    strPORef = IIf(Trim(dtPOHdr.Rows(iLoop).Item("BuyerPONo")) <> "", Trim(dtPOHdr.Rows(iLoop).Item("BuyerPONo")), IIf(Trim(dtPOHdr.Rows(iLoop).Item("IIPONo")) <> "", Trim(dtPOHdr.Rows(iLoop).Item("IIPONo")), FrontObject.removeZeros(Trim(dtPOHdr.Rows(iLoop).Item("pRowID")), 3)))
                    dRow = dtPOHdr.Select("pRowID = '" & Trim(strPORowID) & "'")

                    intExporterMode = 1
                    If Not blnPO Then
                        iVal = dtPOHdr.Select("POTypeID < 20 Or (POTypeID > 40 And POTypeID < 50) ").Length  ' Coordination Order
                        iVal2 = dtPOHdr.Select("POTypeID > 20 And POTypeID < 30 ").Length               ' Sales Order
                        If iVal > 0 And iVal2 > 0 Then
                            intExporterMode = 3
                        ElseIf iVal < 1 And iVal2 > 0 Then
                            intExporterMode = 2
                        End If
                    End If

                    strToolTip = ""
                    iPOTypeID = Val(dtPOHdr.Rows(iLoop).Item("POTypeID"))
                    blnShowCustomer = iPOTypeID < 50 : blnShowVendor = iPOTypeID < 10 Or iPOTypeID > 40
                    strAnchorPOEntry = "javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & strPORowID & Chr(34) & "," & Chr(34) & IIf(iPOTypeID > 50, "302015000", "301015000") & Chr(34) & ");"
                    strAnchorPOItem = "javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & strPORowID & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(iLoop).Item("POItemHdrID") & Chr(34) & "," & Chr(34) & IIf(iPOTypeID > 50, "302015000", "301015000") & Chr(34) & ");"

                    Response.Write("<tr>")
                    If iLoop < 1 Then
                        strAnchorItem = "javascript:jsCallMasterForm('SET','" & Trim(dtItem.Rows(j).Item("ItemID")) & "');"
                        ' -- Item Details -------------------------------------------------------------
                        ' Item Code
                        Response.Write("<td " & strToolTip & " rowspan = '" & dtPOHdr.Rows.Count & "' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver'>")
                        Response.Write("<a class='questions'  href=" & Chr(34) & strAnchorItem & Chr(34) & ">")
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            Response.Write(Trim(dtItem.Rows(j).Item("ItemNo")))
                        Else
                            Response.Write(FrontObject.removeZeros(dtItem.Rows(j).Item("ItemNo")))
                        End If
                        If Trim(dtItem.Rows(j).Item("BaseMatDescr")) <> "" Then Response.Write(" - " & Trim(dtItem.Rows(j).Item("BaseMatDescr")))
                        Response.Write("</a>&nbsp;</td>")

                        ' Patrticulars
                        Response.Write("<td " & strToolTip & " colspan='2'  rowspan = '" & dtPOHdr.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver' >")
                        Response.Write("<a class='questions'  href=" & Chr(34) & strAnchorItem & Chr(34) & " >" & Trim(dtItem.Rows(j).Item("Particulars")) & "</a>")
                        If Trim(dtItem.Rows(j).Item("ItemImageName")) <> "" AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                                   & "Images\" & Trim(dtItem.Rows(j).Item("ItemImageName"))
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                 "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                                 "&Width=120&Height=120"
                            Response.Write("<br/><img src='" & strValue & "' style='cursor: pointer' alt='Item Images' onclick=" & Chr(34) & strAnchorItem & Chr(34) & " />")
                        End If
                        Response.Write("&nbsp;</td>")

                        ' Item Brief Descr(Nom Appel)
                        Response.Write("<td  " & strToolTip & " rowspan = '" & dtPOHdr.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver'>&nbsp;")
                        Response.Write("<a class='questions'  href=" & Chr(34) & strAnchorItem & Chr(34) & " >" & Trim(dtItem.Rows(j).Item("ItemBriefDescr")) & "</a>")
                        Response.Write("</td>")

                        ' Theme
                        Response.Write("<td  " & strToolTip & " rowspan = '" & dtPOHdr.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver'>&nbsp;")
                        Response.Write("<a class='questions'  href=" & Chr(34) & strAnchorItem & Chr(34) & " >" & Trim(dtItem.Rows(j).Item("Theme")) & "</a>")
                        Response.Write("</td>")

                        '' Season
                        'Response.Write("<td  " & strToolTip & " rowspan = '" & dtPOHdr.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver'>&nbsp;")
                        'Response.Write("<a class='questions'  href=" & Chr(34) & strAnchorItem & Chr(34) & " >" & Trim(dtItem.Rows(j).Item("SeasonDescr")) & "</a>")
                        'Response.Write("</td>")
                        '------------------------------------------------------------------------------
                    End If

                    If True Then '' Not blnPORepeat Then
                        '-- PO Item Header Status Icons -----------------------------------------------
                        ' Hot Status
                        Response.Write("<td nowrap align='center' valign='top' class='" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                        Response.Write("<img alt='Set Item Visibility' title='Set Item Visibility' " _
                            & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtPOHdr.Rows(iLoop).Item("HotStatus")), intItemHotStatusRule) & "' " _
                            & " " & IIf(intMode > 0, "style='cursor: pointer' onclick='javascript:TogglePOItemVisibility(this," & Chr(34) & Trim(dtPOHdr.Rows(iLoop).Item("POItemHdrID")) & Chr(34) & "," & intItemHotStatusRule & ")' ", "") & " " _
                            & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")
                        Response.Write("</td>")

                        ' Icon
                        Response.Write("<td nowrap align='center' valign='top' class='" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                        strValue = FrontObject.PurchaseOrderStatus(Val(dtPOHdr.Rows(iLoop).Item("POItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                        strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPOHdr.Rows(iLoop).Item("POItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                        Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' />")
                        Response.Write("</td>")

                        ' Comment 
                        strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," _
                            & Chr(34) & Trim(dtPOHdr.Rows(iLoop).Item("POItemHdrID")) & Chr(34) & "," _
                            & Chr(34) & "52" & Chr(34) & "," _
                            & Chr(34) & Trim(dtPOHdr.Rows(iLoop).Item("IIPONo")) _
                                    & " - " & FrontObject.removeZeros(dtPOHdr.Rows(iLoop).Item("SetItemNo"), 2) _
                                    & Chr(34) & "," _
                            & Chr(34) & strOptionID & Chr(34) & "," _
                            & Chr(34) & "" & strCaptionBuyerPO & " No. - " & Replace(Trim(dtPOHdr.Rows(iLoop).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                    & "" & strCaptionTempPONo & " - " & Trim(dtPOHdr.Rows(iLoop).Item("IIPONo")) & "; " _
                                    & "PO ID - " & FrontObject.removeZeros(dtPOHdr.Rows(iLoop).Item("pRowID"), 3) & "; " _
                                    & IIf(blnShowCustomer, "Customer - " & Replace(Trim(dtPOHdr.Rows(iLoop).Item("Customer")), "'", "&#39;") & "; ", "") _
                                    & IIf(blnShowVendor, "Vendor - " & Replace(Trim(dtPOHdr.Rows(iLoop).Item("Vendor")), "'", "&#39;") & "; ", "") _
                                    & IIf(blnShowCustomer And blnShowVendor And Trim(dtPOHdr.Rows(iLoop).Item("CompanyName")) <> "", "Company - " & Replace(Trim(dtPOHdr.Rows(iLoop).Item("CompanyName")), "'", "&#39;") & "; ", "") _
                                    & "SKU - " & FrontObject.removeZeros(dtPOHdr.Rows(iLoop).Item("SetItemNo"), 2) & "; " _
                                    & "" & IIf(blnShowCustomer, "Customer", "Vendor") & " Item Description - " & Trim(Replace(Replace(Replace(Replace(dtPOHdr.Rows(iLoop).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "")) _
                                    & IIf(blnShowCustomer, "Customer Ref. - " & Replace(Replace(Replace(Trim(dtPOHdr.Rows(iLoop).Item("CustomerItemRef")), Chr(34), ""), "'", "&#039;"), "\", "") & "; ", "") _
                                    & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & " - " & Replace(Replace(Replace(Trim(dtPOHdr.Rows(iLoop).Item("CustomerItemRef2")), Chr(34), ""), "'", "&#039;"), "\", "") & "; " _
                                    & IIf(blnShowVendor, "Vendor Ref. - " & Replace(Replace(Replace(Trim(dtPOHdr.Rows(iLoop).Item("VendorItemRef")), "'", "&#039;"), "\", ""), Chr(34), ""), "") _
                                    & Chr(34) & ")"

                        intAllCommentCount = 0 : intUnreadCommentCount = 0
                        strValue1 = POFxn.GetCommentIcon("52", Trim(dtPOHdr.Rows(iLoop).Item("POItemHdrID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                        strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                        Response.Write("<td nowrap align='center' valign='top' class='" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                        Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                        Response.Write("</td>")


                        ' Enclosures
                        Response.Write("<td nowrap align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                        If dtPOHdr.Rows(iLoop).Item("POItemEnclCount") > 0 Then
                            strValue = strAnchorPOItem
                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                            strValue2 = Format(dtPOHdr.Rows(iLoop).Item("POItemEnclCount"), "0") & " Enclosure(s)"
                            Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                        Else
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                        '------------------------------------------------------------------------------
                    End If

                    If Not blnPORepeat Then
                        '-- PO Details ----------------------------------------------------------------
                        ' Build Tooltip Text
                        strToolTip = ""

                        ' BuyerPONo
                        If Trim(dtPOHdr.Rows(iLoop).Item("BuyerPoNo")) = "" Then
                            strValue = Trim(dtPOHdr.Rows(iLoop).Item("IIPONo"))
                        Else
                            strValue = Mid(Trim(dtPOHdr.Rows(iLoop).Item("BuyerPoNo")), 1, 30)
                            If Len(Trim(dtPOHdr.Rows(iLoop).Item("BuyerPoNo"))) > 30 Then strValue &= "..."
                        End If

                        Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align='center' valign='top' class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " questext2 XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & strValue & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Icon
                        Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='" & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " XXSmall'>")
                        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0 Then
                            strValue = IIf(Val(dtPOHdr.Rows(iLoop).Item("ColorID")) = 2, "green", IIf(Val(dtPOHdr.Rows(iLoop).Item("ColorID")) = 1, "yellow", "red"))
                            Response.Write("&nbsp;<span style='background-color:" & strValue & "'>&nbsp;&nbsp;&nbsp;</span>&nbsp;")
                        End If
                        strValue = FrontObject.PurchaseOrderStatus(Val(dtPOHdr.Rows(iLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                        strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPOHdr.Rows(iLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                        Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                        Response.Write("</td>")

                        ' Comment
                        strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & _
                            Chr(34) & Trim(dtPOHdr.Rows(iLoop).Item("pRowID")) & Chr(34) & "," & _
                            Chr(34) & "51" & Chr(34) & ", " & Chr(34) & FrontObject.removeZeros(dtPOHdr.Rows(iLoop).Item("pRowID"), 3) & Chr(34) & "," & _
                            Chr(34) & strOptionID & Chr(34) & ", " & _
                            Chr(34) & strCaptionBuyerPO & " No. - " & Replace(Trim(dtPOHdr.Rows(iLoop).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                    & strCaptionTempPONo & " - " & Replace(Trim(dtPOHdr.Rows(iLoop).Item("IIPONo")), "'", "&#39;") & "; " _
                                    & "PO ID - " & FrontObject.removeZeros(dtPOHdr.Rows(iLoop).Item("pRowID"), 3) & "; " _
                                    & "Customer - " & Replace(Trim(dtPOHdr.Rows(iLoop).Item("Customer")), "'", "&#39;") & "; " _
                                    & "Vendor - " & Replace(Trim(dtPOHdr.Rows(iLoop).Item("Vendor")), "'", "&#39;") & Chr(34) & ")"

                        intAllCommentCount = 0 : intUnreadCommentCount = 0
                        strValue1 = POFxn.GetCommentIcon("51", Trim(dtPOHdr.Rows(iLoop).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                        strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                        Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='" & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " XXSmall'>")
                        Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                        Response.Write("</td>")

                        ' Enclosures
                        Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='" & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " XXSmall'>")
                        If dtPOHdr.Rows(iLoop).Item("POEnclCount") > 0 Then
                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                            strValue2 = Format(dtPOHdr.Rows(iLoop).Item("POEnclCount"), "0") & " Enclosure(s)"
                            Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strAnchorPOEntry & "' />")
                        Else
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        ' Link to Partners' site
                        Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " XXSmall'>")
                        strValue = ""
                        If Trim(dtPOHdr.Rows(iLoop).Item("BuyerPONo")) <> "" Then
                            strValue = FrontObject.GetPartnersURL("01", Trim(dtPOHdr.Rows(iLoop).Item("CustomerID")), Trim(dtPOHdr.Rows(iLoop).Item("VendorID")))
                        End If
                        If Trim(strValue) <> "" Then
                            strValue = Replace(Replace(strValue, "##NO##", Trim(dtPOHdr.Rows(iLoop).Item("BuyerPONo"))), "'", "&#039;")
                            strValue = "javascript:OpenFormParamEx(" & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "_blank" & Chr(34) & ", " & Chr(34) & Chr(34) & ", 0);"
                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wlink.gif"
                            Response.Write("<img style='cursor: pointer' alt='Open PO' title='Open PO' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' >")
                        Else
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " questext2 XXSmall'>")
                        dRow0 = dtPOHdr.Select("POItemStatus = 0")
                        If dRow0.Length > 0 AndAlso dtPOHdr.Rows(iLoop).Item("TeamMode") > 0 And CommonFxn.User.ContactType < 1 Then
                            strValue = "javascript:jsCallMasterForm(" & Chr(34) & "POWIZ" & Chr(34) & "," & Chr(34) & Trim(dRow0(0).Item("POItemHdrID")) & Chr(34) & ", " & Chr(34) & IIf(iPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")"
                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif"
                            Response.Write("<img style='cursor: pointer' alt='PO Wizard...' title='PO Wizard...' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' />")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        ' Order Qty
                        Response.Write("<td " & strToolTip & " nowrap rowspan='" & dRow.Length & "' align='right' valign='top' class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " questext2 XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "' >" & Val(dtPOHdr.Rows(iLoop).Item("Qty")) & "")
                        Response.Write("</a>&nbsp;</td>")

                        ' Customer
                        Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align='center' valign='top' class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " questext2 XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "' >" & IIf(blnShowCustomer, Trim(dtPOHdr.Rows(iLoop).Item("Customer")), Trim(dtPOHdr.Rows(iLoop).Item("CompanyName"))) & "")
                        If blnShowCustomer Then
                            If Trim(dtPOHdr.Rows(iLoop).Item("BuyerDescr")) <> "" Or Trim(dtPOHdr.Rows(iLoop).Item("CustomerDepartment")) <> "" Then Response.Write("<br />(")
                            If Trim(dtPOHdr.Rows(iLoop).Item("CustomerDepartment")) <> "" Then Response.Write(Trim(dtPOHdr.Rows(iLoop).Item("CustomerDepartment")))
                            If Trim(dtPOHdr.Rows(iLoop).Item("BuyerDescr")) <> "" And Trim(dtPOHdr.Rows(iLoop).Item("CustomerDepartment")) <> "" Then Response.Write(" - ")
                            If Trim(dtPOHdr.Rows(iLoop).Item("BuyerDescr")) <> "" Then Response.Write(Trim(dtPOHdr.Rows(iLoop).Item("BuyerDescr")))
                            If Trim(dtPOHdr.Rows(iLoop).Item("BuyerDescr")) <> "" Or Trim(dtPOHdr.Rows(iLoop).Item("CustomerDepartment")) <> "" Then Response.Write(")")
                        End If
                        Response.Write("</a>&nbsp;</td>")

                        ' Vendor
                        Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align='center' valign='top' class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " questext2 XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "' >" & IIf(blnShowVendor, Trim(dtPOHdr.Rows(iLoop).Item("Vendor")), Trim(dtPOHdr.Rows(iLoop).Item("CompanyName"))) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Season
                        Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align='center' valign='top' class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " questext2 XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "' >" & Trim(dtPOHdr.Rows(iLoop).Item("SeasonDescr")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Order Type 
                        Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align='center' valign='top' class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " questext2 XXSmall'>")
                        iVal = Val(dtPOHdr.Rows(iLoop).Item("OrderType"))  ' 0~Initial(IN)|1~Repeat(RE)|2~Promotional(PR)
                        strValue = IIf(iVal > 0, IIf(iVal > 1, "PR", "RE"), "IN")
                        strValue2 = IIf(iVal > 0, IIf(iVal > 1, "Promotional", "Repeat"), "Initial")
                        Response.Write("<a id='ancPOOrderType_" & iRow & "' name='ancPOOrderType_" & iRow & "' class='AncHomePage' title='" & strValue2 & "' href='javascript:SetPOOrderType(" & iRow & ");'>" & strValue & "</a>")
                        Response.Write("</td>")
                    End If
                    '------------------------------------------------------------------------------

                    '-- Deliveries Details --------------------------------------------------------
                    ' Port of Discharge
                    Response.Write("<td " & strToolTip & " align=left valign=top class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " questext2'>")
                    Response.Write("<a class='questions'  href='" & strAnchorPOItem & "' >" & Trim(dtPOHdr.Rows(iLoop).Item("PortofDischarge")) & "</a>")

                    Response.Write("<input type='hidden' name='hdItemID_" & iRow & "' id='hdItemID_" & iRow & "' value='" & Trim(dtItem.Rows(j).Item("ItemID")) & "' />")
                    Response.Write("<input type='hidden' name='hdPORowID_" & iRow & "' id='hdPORowID_" & iRow & "' value='" & Trim(dtPOHdr.Rows(iLoop).Item("pRowID")) & "' />")
                    Response.Write("<input type='hidden' name='hdPOItemHdrID_" & iRow & "' id='hdPOItemHdrID_" & iRow & "' value='" & Trim(dtPOHdr.Rows(iLoop).Item("POItemHdrID")) & "' />")
                    Response.Write("<input type='hidden' name='hdPOItemDtlID_" & iRow & "' id='hdPOItemDtlID_" & iRow & "' value='" & Trim(dtPOHdr.Rows(iLoop).Item("POItemDtlID")) & "' />")
                    Response.Write("<input type='hidden' name='hdPOCustomerID_" & iRow & "' id='hdPOCustomerID_" & iRow & "' value='" & Trim(dtPOHdr.Rows(iLoop).Item("CustomerID")) & "' />")
                    Response.Write("<input type='hidden' name='hdPOVendorID_" & iRow & "' id='hdPOVendorID_" & iRow & "' value='" & Trim(dtPOHdr.Rows(iLoop).Item("VendorID")) & "' />")

                    Response.Write("<input type='hidden' name='hdPOTeamMode_" & iRow & "' id='hdPOTeamMode_" & iRow & "' value='" & IIf(True OrElse Val(dtPOHdr.Rows(iLoop).Item("POStatus")) <= 20, Trim(dtPOHdr.Rows(iLoop).Item("IsCoordinator")), "") & "' />")
                    Response.Write("<input type='hidden' name='hdPOTypeID_" & iRow & "' id='hdPOTypeID_" & iRow & "' value='" & iPOTypeID & "' />")

                    Response.Write("<input type='hidden' name='hdTnAGenerate_POEntryDt_" & iRow & "' id='hdTnAGenerate_POEntryDt_" & iRow & "' value='" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_POEntryDt")) & "' />")
                    Response.Write("<input type='hidden' name='hdTnAGenerate_POReceiptDt_" & iRow & "' id='hdTnAGenerate_POReceiptDt_" & iRow & "' value='" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_POReceiptDt")) & "' />")
                    Response.Write("<input type='hidden' name='hdTnAGenerate_BuyerPODt_" & iRow & "' id='hdTnAGenerate_BuyerPODt_" & iRow & "' value='" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_BuyerPODt")) & "' />")
                    Response.Write("<input type='hidden' name='hdTnAGenerate_SystemDt_" & iRow & "' id='hdTnAGenerate_SystemDt_" & iRow & "' value='" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_SystemDt")) & "' />")

                    Response.Write("<input type='hidden' name='hdTnAGenerate_21_DeliveryDt_" & iRow & "' id='hdTnAGenerate_21_DeliveryDt_" & iRow & "' value='" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_21_DeliveryDt")) & "' />")
                    Response.Write("<input type='hidden' name='hdTnAGenerate_22_ConfirmDelDt_" & iRow & "' id='hdTnAGenerate_22_ConfirmDelDt_" & iRow & "' value='" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_22_ConfirmDelDt")) & "' />")
                    Response.Write("<input type='hidden' name='hdTnAGenerate_23_ShipTargetDt_" & iRow & "' id='hdTnAGenerate_23_ShipTargetDt_" & iRow & "' value='" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_23_ShipTargetDt")) & "' />")
                    Response.Write("<input type='hidden' name='hdTnAGenerate_25_ETD_" & iRow & "' id='hdTnAGenerate_25_ETD_" & iRow & "' value='" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_25_ETD")) & "' />")
                    Response.Write("<input type='hidden' name='hdTnAGenerate_23_ExFactoryDt_" & iRow & "' id='hdTnAGenerate_23_ExFactoryDt_" & iRow & "' value='" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_23_ExFactoryDt")) & "' />")
                    Response.Write("&nbsp;</td>")

                    ' Ship-Via
                    Response.Write("<td " & strToolTip & " align=left valign=top class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " questext2'>")
                    Response.Write("<a class='questions' href='" & strAnchorPOItem & "'>" & Trim(dtPOHdr.Rows(iLoop).Item("Shipvia")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Delivery 
                    Response.Write("<td " & strToolTip & " nowrap align=left valign=top class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " questext2'>")
                    Response.Write("<a class='questions' href='" & strAnchorPOItem & "' >" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item(IIf(blnShowCommercialInfo, "LatestDeliveryDt", "ShipTargetDt")), 1, True, False) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Ex-Factory
                    Response.Write("<td " & strToolTip & " nowrap align=left valign=top class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " questext2'>")
                    Response.Write("<a class='questions' href='" & strAnchorPOItem & "'>" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("ExFactory"), 1, True, False) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' TnA Message
                    strTnAMsg = Trim(dtPOHdr.Rows(iLoop).Item("POTnAMessage"))

                    blnGenerateTnA = Trim(strTnAMsg) = "" AndAlso Val(dtPOHdr.Rows(iLoop).Item("IsTnAOwner")) > 0 _
                        AndAlso Val(dtPOHdr.Rows(iLoop).Item("POStatus")) = IIf(IsPOApprovalEnabled, 70, 0) _
                        AndAlso dtPOHdr.Rows(iLoop).Item("POItemStatus") = 0 _
                        AndAlso Val(dtPOHdr.Rows(iLoop).Item("TnAWorkStarted")) < 1

                    ' Show TnA Cells
                    Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & "' >")
                    If Trim(strTnAMsg) <> "" Then
                        Response.Write("<a class='ErrorMessage XXSmall' href='" & strAnchorPOItem & "' >" & Trim(strTnAMsg) & "</a>&nbsp;</a>")
                    Else '  TnA String
                        Response.Write("<div id='dvTnAEndDate_" & iRow & "' name='dvTnAEndDate_" & iRow & "' nowrap style='display:" & IIf(Not IsDBNull(dtPOHdr.Rows(iLoop).Item("EndDt")), "", "none") & "'>")

                        ' Delete TnA
                        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/undo.gif"
                        If blnGenerateTnA Then Response.Write("&nbsp;<img style='cursor: pointer' alt='Delete TnA...' title='Delete TnA...' src='" & strValue1 & "' onclick='javascript:jsDeletePOTnA(" & iRow & ");' />")
                        Response.Write("<a class='questext2' href='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(iLoop).Item("POItemDtlID") & Chr(34) & ", " & Chr(34) & IIf(iPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")'>")

                        ' Comment 
                        intAllCommentCount = 0 : intUnreadCommentCount = 0 : strValue2 = ""
                        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"

                        intAllCommentCount = POFxn.POTnAHasComments(Trim(dtPOHdr.Rows(iLoop).Item("POItemDtlID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.All, POClass.CommentForEnum.Anybody)
                        If intAllCommentCount < 1 Then
                            strValue1 &= "clipempty.gif"
                        Else
                            intUnreadCommentCount = POFxn.POTnAHasComments(Trim(dtPOHdr.Rows(iLoop).Item("POItemDtlID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.ForMeOnly)
                            If intUnreadCommentCount > 0 Then
                                strValue1 &= "clipred.gif"
                                strValue2 &= Format(intUnreadCommentCount, "#") & " of "
                            Else : strValue1 &= "clip.gif"
                            End If
                            strValue2 &= Format(intAllCommentCount, "#") & " "
                        End If
                        strValue2 &= "Comments"
                        Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' border='0' />")
                        Response.Write("<span id='spnPOTnADate_" & iRow & "' name='spnPOTnADate_" & iRow & "' style='cursor: pointer' class='questions'>" & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("EndDt"), 1, True, False) & "</span></a></div>")

                        Response.Write("<div id='dvTnAGenerate_" & iRow & "' name='dvTnAGenerate_" & iRow & "' nowrap style = 'display:" & IIf(IsDBNull(dtPOHdr.Rows(iLoop).Item("EndDt")) AndAlso blnGenerateTnA, "", "none") & "'>")
                        Response.Write(FrontObject.BuildHTMLRadioList("New PO~1|Repeat PO~2|Revise PO<br/>(Replace existing PO)~3|Revise PO<br/>(Qty Split)~4", "POTnAGenerateOption_" & iRow, "1", , , , False))
                        Response.Write("<input type='button' id='btnPOTnAGenerate_" & iRow & "' name='btnPOTnAGenerate_" & iRow & "' value='Update' onclick='javascript:jsPOTnAGenerate(" & iRow & ");' class='InputButtonBorder XXSmall' style='width:60px;height:20px' />")
                        Response.Write("<input type='button' id='btnMoveCopyTnA_OnHelpSelction_" & iRow & "' name='btnMoveCopyTnA_OnHelpSelction_" & iRow & "' value='' onclick='javascript:jsMoveCopyTnA_ViaAJAX(" & iRow & ");' class='InputButtonBorder XXSmall' style='width:0px;height:0px;display:none' />")
                        Response.Write("<input type='hidden' id='hdMoveCopyTnA_SelectedValue_" & iRow & "' name='hdMoveCopyTnA_SelectedValue_" & iRow & "' value='' />")
                        Response.Write("</div>")
                        Response.Write("<span id='spnErrorMsg_" & iRow & "' name='spnErrorMsg_" & iRow & "' class='ErrorMessage XXSmall' style='display:none'>&nbsp;</span>")
                    End If
                    Response.Write("</td>")

                    Response.Write("<td width='1%' align=left valign=top class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & "' >")
                    If CommonFxn.User.ContactType < 1 Then
                        strValue = "javascript:jsCallMasterForm(" & Chr(34) & "POTNAWIZ" & Chr(34) & "," & Chr(34) & Trim(dtPOHdr.Rows(iLoop).Item("POItemDtlID")) & Chr(34) & ", " & Chr(34) & IIf(iPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")"
                        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif"
                        Response.Write("<img id='imgPOTnAWizad_" & iRow & "' name='imgPOTnAWizad_" & iRow & "' alt='PO TnA Wizard...' title='PO TnA Wizard...' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' style='cursor: pointer;visibility:" & IIf(Not IsDBNull(dtPOHdr.Rows(iLoop).Item("EndDt")), "", "hidden") & "' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    strItemRef = ""
                    If blnShowCustomer Then
                        strItemRef = Trim(dtPOHdr.Rows(iLoop).Item("CustomerItemRef"))
                    Else
                        strItemRef = Trim(dtPOHdr.Rows(iLoop).Item("VendorItemRef"))
                    End If
                    If Trim(strItemRef) <> "" Then
                        If Trim(dtPOHdr.Rows(iLoop).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtPOHdr.Rows(iLoop).Item("ColorDescr")) & ")"
                    ElseIf Trim(dtPOHdr.Rows(iLoop).Item("SetItemID")) = "" Then
                        strItemRef = Trim(dtPOHdr.Rows(iLoop).Item("ItemSet"))
                    Else
                        strItemRef = FrontObject.removeZeros(dtPOHdr.Rows(iLoop).Item("SetItemNo"), 2)
                        If Trim(dtPOHdr.Rows(iLoop).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtPOHdr.Rows(iLoop).Item("ColorDescr")) & ")"
                    End If

                    If blnBulkUpdateTnA Then
                        Response.Write("<td width='1%' align=center valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >&nbsp;")
                        If Trim(strTnAMsg) = "" Then
                            strValue1 = CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_POEntryDt")) _
                                & Chr(7) & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_POReceiptDt")) _
                                & Chr(7) & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_BuyerPODt")) _
                                & Chr(7) & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_SystemDt"))

                            strValue2 = CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_21_DeliveryDt")) _
                                & Chr(7) & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_22_ConfirmDelDt")) _
                                & Chr(7) & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_23_ShipTargetDt")) _
                                & Chr(7) & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_25_ETD")) _
                                & Chr(7) & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(iLoop).Item("TnAGenerate_23_ExFactoryDt"))

                            strValue = Trim(dtPOHdr.Rows(iLoop).Item("POItemDtlID")) & "|" & Trim(strPORef) & " - " & Trim(strItemRef) _
                                & "|" & Trim(strValue1) & "|" & Trim(strValue2)
                            Response.Write("<input type='checkbox' id='chkGenerateTnASelect_" & intPOGenerateTnA & "' name='chkGenerateTnASelect_" & intPOGenerateTnA & "' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                            intPOGenerateTnA += 1
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If

                    '------------------------------------------------------------------------------

                    '-- Team Details --------------------------------------------------------------
                    If Not blnPORepeat Then
                        ' Team MR
                        Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align='center' valign='top' class='BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorPOEntry & "' >" & Trim(dtPOHdr.Rows(iLoop).Item("MR")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Team QR
                        Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align='center' valign='top' class='BorderRightSilver " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorPOEntry & "' >" & Trim(dtPOHdr.Rows(iLoop).Item("QR")) & "</a>")
                        Response.Write("&nbsp;</td>")
                        '------------------------------------------------------------------------------
                    End If

                    ' Remove Checkbox
                    If blnDelete Then
                        Response.Write("<td align='center' valign='top' class='BorderRightSilver " & IIf(iLoop < 1, "BorderTopSilver", "BorderTop") & " XXSmall'>")
                        If dtPOHdr.Rows(iLoop).Item("TeamMode") > 0 Then
                            strValue = Trim(dtPOHdr.Rows(iLoop).Item("POItemHdrID")) & "|" & Trim(strPORef)
                            Response.Write("<input type='checkbox' id='chkSelect_" & iRow & "' name='chkSelect_" & iRow & "' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                        End If
                        Response.Write("&nbsp;</td>")
                    End If
                    Response.Write("</tr>")
                    iRow += 1
                Next
            Next
            iLoop = IIf(blnDelete, 1, 0)
            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & IIf(blnBulkUpdateTnA, 29, 28) + iLoop & "'>")
            Response.Write("<input type='hidden' id='hdCheckBoxCountGenerateTnA' name='hdCheckBoxCountGenerateTnA' value='" & intPOGenerateTnA & "' />")
            Response.Write("<input type='hidden' id='hdRowCount' name='hdRowCount' value='" & iRow & "' />")
            Response.Write("&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Save Via Ajax "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function SetDefaultPOTnADates_SaveViaAJAX(ByVal strPOTnADates As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            FrontObject.SetCollection(CommonFxn.User.UserPreferences, strPOTnADates, "POTnADates")
            If CommonFxn.ExecuteQuery("UPDATE UserMaster SET POTnADates = '" & strPOTnADates & "' WHERE pUserID = '" & CommonFxn.User.ID & "' ") < 0 Then Return "Could not Update Default Value."
            Return ""
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function SetPOOrderType_SaveViaAJAX(ByVal strPOID As String, ByVal sOrderType As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strPOID) = "" OrElse Trim(sOrderType) = "" Then Return "Incorrect Parameters."
            If CommonFxn.ExecuteQuery("UPDATE POHdr SET OrderType = " & Val(sOrderType) & " WHERE pRowID = '" & Trim(strPOID) & "' ") < 0 Then Return "Could not Update Order Type."
            Return ""
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GeneratePOTnA_ViaAJAX(ByVal strPOItemDtlID As String, ByVal strStartDates As String, ByVal strEndDates As String, ByVal strIsRepeat As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            Dim arrDateTypeSelection(), arrDate(), strStartDate, strEndDate, strView As String
            Dim intError, intDaysDifference As Integer
            Dim dtStartDt, dtEndDt As Object
            Dim strQry, strDateTypeSelection As String

            If Trim(strPOItemDtlID) = "" OrElse Trim(strStartDates) = "" OrElse Trim(strEndDates) = "" Then Return "Incorrect Parameters."

            ' ---- Get Date Selection --------------------------------------------
            strDateTypeSelection = Trim(CommonFxn.User.UserPreferences.Item("POTnADates"))
            If Trim(strDateTypeSelection) = "" Then strDateTypeSelection = "1~4"

            arrDateTypeSelection = Split(strDateTypeSelection, "~")
            If arrDateTypeSelection.Length < 2 Then ReDim Preserve arrDateTypeSelection(1)
            ' --------------------------------------------------------------------

            ' ---- Get Dates -----------------------------------------------------
            arrDate = Split(strStartDates, Chr(7))
            If arrDate.Length < 10 Then ReDim Preserve arrDate(9)
            strStartDate = Trim(arrDate(Val(arrDateTypeSelection(0))))

            arrDate = Split(strEndDates, Chr(7))
            If arrDate.Length < 10 Then ReDim Preserve arrDate(9)
            strEndDate = Trim(arrDate(Val(arrDateTypeSelection(1))))
            ' --------------------------------------------------------------------

            ' ---- Validate Dates ------------------------------------------------
            ' Start Date
            strView = FrontObject.IsHoliday(strStartDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strStartDate = FrontObject.GetWorkingDay(strStartDate, 0, 1)
            End If

            ' Delivery Target
            strView = FrontObject.IsHoliday(strEndDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strEndDate = FrontObject.GetWorkingDay(strEndDate, 0, -1)
            End If

            ' Day Difference
            intDaysDifference = CommonFxn.DateCheck.GetStringDatesDifference(strStartDate, strEndDate)
            If intDaysDifference < 0 Then Return "Incorrect date range."
            ' -------------------------------------------------------------------------------

            ' ---- Validate Dates ------------------------------------------------
            intError = 0 : dtStartDt = DBNull.Value : dtEndDt = DBNull.Value
            Try
                dtStartDt = CommonFxn.DateCheck.GetStringToDate(strStartDate)
                dtEndDt = CommonFxn.DateCheck.GetStringToDate(strEndDate)
            Catch ex As Exception
                intError = 1
            End Try

            If intError < 1 Then If IsDBNull(dtStartDt) Or IsDBNull(dtEndDt) Then intError = 1
            If intError < 1 Then If CommonFxn.DateCheck.GetDatesDifference(dtStartDt, dtEndDt) < 1 Then intError = 1
            If intError > 0 Then Return "The TnA Start / End Date is invalid. Could not generate TnA."
            ' --------------------------------------------------------------------

            ' ---- Update OrderType Into POHdr For Repeat PO ---------------------
            If Val(strIsRepeat) > 1 Then
                strQry = " UPDATE POHdr SET OrderType = 1 " & _
                    " FROM POHdr " & _
                    " INNER JOIN POItemHdr Hdr ON Hdr.POID = POHdr.pRowID " & _
                    " INNER JOIN POItemDtl Dtl ON Dtl.POItemHdrID = Hdr.pRowID " & _
                    " WHERE Dtl.pRowID = '" & Trim(strPOItemDtlID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return "Could not Update PO as repeat."
            End If
            ' --------------------------------------------------------------------

            ' ---- Generate TnA --------------------------------------------------
            If Not POFxn.GeneratePOTnA(strPOItemDtlID, dtStartDt, dtEndDt) Then Return "Could not generate TnA"
            ' --------------------------------------------------------------------

            ' ---- Get End Date --------------------------------------------------
            strQry = " SELECT EndDt FROM POItemDtl " & _
               " WHERE pRowID = '" & Trim(strPOItemDtlID) & "' "
            Dataset = CommonFxn.GetData(strQry)

            If IsNothing(Dataset) OrElse Dataset.Tables.Count < 1 OrElse Dataset.Tables(0).Rows.Count < 1 OrElse IsDBNull(Dataset.Tables(0).Rows(0).Item("EndDt")) Then Return "Could not get PO End Date|TnA Generated"
            ' --------------------------------------------------------------------

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            Return "|" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(0).Item("EndDt"), intDtFormat, False, True)
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function MoveCopyTnA_ViaAJAX(ByVal strPOItemDtlID_To As String, ByVal strPOItemDtlID_From As String, ByVal strAction As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            If Trim(strPOItemDtlID_To) = "" OrElse Trim(strPOItemDtlID_From) = "" OrElse Trim(strAction) = "" Then Return "Incorrect Parameters."
            Dim strQry As String

            ' ---- Move & Copy TnA -----------------------------------------------
            If Val(strAction) > 3 Then                           '' 3~Move|4~Copy TnA
                If Not POFxn.CopyPOTnA(strPOItemDtlID_To, strPOItemDtlID_From) Then Return "Could not copy TnA."
            Else
                If Not POFxn.MovePOTnA(strPOItemDtlID_To, strPOItemDtlID_From) Then Return "Could not move TnA."
            End If
            ' --------------------------------------------------------------------

            ' ---- Get End Date --------------------------------------------------
            strQry = "SELECT EndDt FROM POItemDtl " & _
               " WHERE pRowID = '" & Trim(strPOItemDtlID_To) & "' "
            Dataset = CommonFxn.GetData(strQry)

            If IsNothing(Dataset) OrElse Dataset.Tables.Count < 1 OrElse Dataset.Tables(0).Rows.Count < 1 OrElse IsDBNull(Dataset.Tables(0).Rows(0).Item("EndDt")) Then Return "Could not get PO End Date|TnA Generated"
            ' --------------------------------------------------------------------

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            Return "|" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(0).Item("EndDt"), intDtFormat, False, True)
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function DeletePOTnA_ViaAJAX(ByVal strPOItemDtlID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            Dim strRtn As String = ""
            If Trim(strPOItemDtlID) = "" Then Return ""
            If Not POFxn.DeletePOTnA(strPOItemDtlID) Then
                strRtn = " Could Not Delete POTnA"
            End If
            Return strRtn
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            POFxn = New POClass(CommonFxn)

            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function
#End Region

#Region " Delete, Hold, Approve, Cancel, Close, Rework, Generate TnA "
        Protected Sub btnBulkUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim strTemp, arrCheck(), arrRow(), strStatus, strAddOnParam As String
            Dim i, iStatus As Integer

            iStatus = Val(Request("hdBulkActionType"))
            If iStatus < 1 Then Exit Sub

            '' Move TnA
            strAddOnParam = Trim(Request("hdBulkUpdateAddParam"))

            If iStatus = 177 OrElse iStatus = 178 Then '' Move & Copy TnA
                arrRow = Split(strAddOnParam, "|")
                If arrRow.Length < 2 Then ReDim Preserve arrRow(1)
                If iStatus = 177 Then
                    If Not POFxn.MovePOTnA(arrRow(0), arrRow(1)) Then
                        ErrorCode2Msg("Count Not Move TnA")
                    End If
                Else
                    If Not POFxn.CopyPOTnA(arrRow(0), arrRow(1)) Then
                        ErrorCode2Msg("Count Not Copy TnA")
                    End If
                End If
                dtItem = FillData()
                Exit Sub
            End If

            strTemp = Trim(Request("hdBulkActionParameter"))

            If Trim(strTemp) = "" Then Exit Sub

            arrCheck = Split(strTemp, "~")

            For i = 0 To arrCheck.Length - 1
                arrRow = Split(arrCheck(i), "|")
                If Trim(arrRow(0)) = "" Or arrRow.Length < 2 Then Continue For

                If arrRow.Length < 4 Then ReDim Preserve arrRow(3)
                If iStatus = 93 Then
                    strTemp = POFxn.RemovePO(arrRow(0))
                ElseIf iStatus = 95 Then
                    strTemp = POFxn.DeletePOTnA(arrRow(0))
                ElseIf iStatus = 99 Then
                    strTemp = POFxn.ComputePO_CBM_Weight(arrRow(0))
                ElseIf iStatus = 101 Then
                    strTemp = GeneratePOTnA(arrRow(0), arrRow(2), arrRow(3))
                ElseIf iStatus = 102 Then
                    strTemp = GeneratePOTnA(arrRow(0), arrRow(2), arrRow(3), 2)
                Else
                    strStatus = Format(IIf(iStatus < 90, iStatus, 0), "00")
                    strTemp = POFxn.SavePOStatus(arrRow(0), strStatus, strAddOnParam)
                End If
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(Trim(strTemp) <> "", 0, 1) _
                    & "`" & IIf(Trim(arrRow(1)) <> "", Trim(arrRow(1)), FrontObject.removeZeros(arrRow(0), 3)) _
                    & "`" & strTemp
            Next
            dtItem = FillData()
        End Sub

        Private Function GeneratePOTnA(ByVal strPOItemDtlID As String, ByVal strStartDates As String, ByVal strEndDates As String, Optional ByVal iIsRepeat As Integer = 0) As String
            Dim strQry, arrDateTypeSelection(), arrDate(), strStartDate, strEndDate, strView, strDateTypeSelection As String
            Dim intError, intDaysDifference As Integer
            Dim dtStartDt, dtEndDt As Object

            strDateTypeSelection = Trim(CommonFxn.User.UserPreferences.Item("POTnADates"))
            If Trim(strDateTypeSelection) = "" Then strDateTypeSelection = "1~4"

            ' ---- Get Date Selection --------------------------------------------
            arrDateTypeSelection = Split(strDateTypeSelection, "~")
            If arrDateTypeSelection.Length < 2 Then ReDim Preserve arrDateTypeSelection(1)
            ' --------------------------------------------------------------------

            ' ---- Get Dates -----------------------------------------------------
            arrDate = Split(strStartDates, Chr(7))
            If arrDate.Length < 10 Then ReDim Preserve arrDate(9)
            strStartDate = Trim(arrDate(Val(arrDateTypeSelection(0))))

            arrDate = Split(strEndDates, Chr(7))
            If arrDate.Length < 10 Then ReDim Preserve arrDate(9)
            strEndDate = Trim(arrDate(Val(arrDateTypeSelection(1))))
            ' --------------------------------------------------------------------

            ' ---- Validate Dates ------------------------------------------------
            ' Start Date
            strView = FrontObject.IsHoliday(strStartDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strStartDate = FrontObject.GetWorkingDay(strStartDate, 0, 1)
            End If

            ' Delivery Target
            strView = FrontObject.IsHoliday(strEndDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strEndDate = FrontObject.GetWorkingDay(strEndDate, 0, -1)
            End If

            ' Day Difference
            intDaysDifference = CommonFxn.DateCheck.GetStringDatesDifference(strStartDate, strEndDate)
            If intDaysDifference < 0 Then Return "Incorrect date range."
            ' -------------------------------------------------------------------------------

            ' ---- Validate Dates ------------------------------------------------
            intError = 0 : dtStartDt = DBNull.Value : dtEndDt = DBNull.Value
            Try
                dtStartDt = CommonFxn.DateCheck.GetStringToDate(strStartDate)
                dtEndDt = CommonFxn.DateCheck.GetStringToDate(strEndDate)
            Catch ex As Exception
                intError = 1
            End Try

            If intError < 1 Then If IsDBNull(dtStartDt) Or IsDBNull(dtEndDt) Then intError = 1
            If intError < 1 Then If CommonFxn.DateCheck.GetDatesDifference(dtStartDt, dtEndDt) < 1 Then intError = 1
            If intError > 0 Then Return "The TnA Start / End Date is invalid.  Could not generate TnA."
            ' --------------------------------------------------------------------

            ' ---- Update Into POHdr----------------------------------------------
            'strQry = " UPDATE POHdr SET OrderType = 1 " & _
            '    " FROM POHdr " & _
            '    " INNER JOIN POItemHdr Hdr ON Hdr.POID = POHdr.pRowID " & _
            '    " INNER JOIN POItemDtl Dtl ON Dtl.POItemHdrID = Hdr.pRowID " & _
            '    " WHERE Dtl.pRowID = '" & Trim(strPOItemDtlID) & "' "
            'If CommonFxn.ExecuteQuery(strQry) < 0 Then
            '    Return "Could not generate TnA."
            'End If
            ' --------------------------------------------------------------------

            ' ---- Generate TnA --------------------------------------------------
            If Not POFxn.GeneratePOTnA(strPOItemDtlID, dtStartDt, dtEndDt) Then
                Return "Could not generate TnA for some of the Items"
            End If
            ' --------------------------------------------------------------------

            Return ""
        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            ''  lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX -----------------------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POProcessing,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' -------------------------------------------------------------------------------------

            ' ---- Include Script Files -----------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' -------------------------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('POPROCESSING', POProcessing, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '---- Global Variable Intialization for C1 Wondow Object ------------------------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '--------------------------------------------------------------------------------------

            ' ---- Set Default Value --------------------------------------------------------------
            sbScript.Append("function jsSelectDefaultPOTnADates(){" & vbNewLine)
            sbScript.Append("  if (AjaxObj == null) return;" & vbNewLine)
            sbScript.Append("  var sVal, sRtnVal, sMsg = ''; " & vbNewLine)
            sbScript.Append("  sVal = GetValueByID('hdDefaultPOTnADates'); " & vbNewLine)
            sbScript.Append("  if(IsBlank(sVal)) return;" & vbNewLine)
            sbScript.Append("  sRtnVal = AjaxObj.SetDefaultPOTnADates_SaveViaAJAX(sVal);" & vbNewLine)
            sbScript.Append("  if (sRtnVal == null || sRtnVal.value == null)" & vbNewLine)
            sbScript.Append("    sMsg = 'Error.Could not Save';" & vbNewLine)
            sbScript.Append("  else sMsg = sRtnVal.value; " & vbNewLine)
            sbScript.Append("  if(!IsBlank(sMsg)) alert(sMsg); " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -------------------------------------------------------------------------------------

            ' ---- Set Order Type -----------------------------------------------------------------
            sbScript.Append("function SetPOOrderType(iRow) {" & vbNewLine)
            sbScript.Append(" if(AjaxObj == null) return;" & vbNewLine)
            sbScript.Append(" var sVal, sPOID, sRtnVal, iStatus;" & vbNewLine)
            sbScript.Append(" sPOID = GetValueByID('hdPORowID_' + iRow);" & vbNewLine)
            sbScript.Append(" sVal = GetValueByID('ancPOOrderType_' + iRow,'html');" & vbNewLine)
            sbScript.Append(" if(IsBlank(sPOID)||IsBlank(sVal)) return;" & vbNewLine)
            sbScript.Append(" iStatus = (sVal != 'IN'? (sVal != 'RE'? 2 : 1) : 0);" & vbNewLine)      ' 0~Initial(IN)|1~Repeat(RE)|2~Promotional(PR)
            sbScript.Append(" iStatus = (iStatus > 1 ? 0 : (iStatus + 1));" & vbNewLine)
            sbScript.Append(" sRtnVal = AjaxObj.SetPOOrderType_SaveViaAJAX(sPOID, iStatus);" & vbNewLine)
            sbScript.Append(" if(sRtnVal == null || sRtnVal.value == null || !IsBlank(sRtnVal.value)) { " & vbNewLine)
            sbScript.Append("   alert(sRtnVal.value); " & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("  } " & vbNewLine)
            sbScript.Append(" sVal=(iStatus > 0 ? (iStatus > 1 ? 'PR' : 'RE') : 'IN');" & vbNewLine)
            sbScript.Append(" sRtnVal=(iStatus > 0 ? (iStatus > 1 ? 'Promotional' : 'Repeat') : 'Initial');" & vbNewLine)
            sbScript.Append(" SetValueByID('ancPOOrderType_' + iRow, 'html', sVal);" & vbNewLine)
            sbScript.Append(" SetAttributeByID('ancPOOrderType_' + iRow, 'html', 'title', sRtnVal);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -------------------------------------------------------------------------------------

            '---- Generate POTnA ------------------------------------------------------------------
            sbScript.Append("function jsPOTnAGenerate(iRow) {" & vbNewLine)
            sbScript.Append(" var sPOItemDtlRow, iAction, sVal, sMsg; " & vbNewLine)
            sbScript.Append(" sPOItemDtlRow = GetValueByID('hdPOItemDtlID_' + iRow); " & vbNewLine)
            sbScript.Append(" iAction = getInteger(GetValueByID('hdPOTnAGenerateOption_' + iRow)); " & vbNewLine)
            sbScript.Append(" if(IsBlank(sPOItemDtlRow)|| iAction < 1) return;" & vbNewLine)
            sbScript.Append(" if(iAction < 3){          //1~New|2~Repeat" & vbNewLine)
            sbScript.Append("   jsGeneratePOTnA_ViaAJAX(sPOItemDtlRow, iAction, iRow);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append(" else {                    // Move & Copy TnA" & vbNewLine)
            sbScript.Append("   sVal = " & Chr(34) & "Convert(int, POHdr.[Status]) in (0,20,70) AND POItemHdr.[Status] in (0,20,70) " & Chr(34) & " " & vbNewLine)
            sbScript.Append("       + " & Chr(34) & " AND POHdr.CustomerID = '" & Chr(34) & "+ GetValueByID('hdPOCustomerID_' + iRow) +" & Chr(34) & "' " & Chr(34) & " " & vbNewLine)
            sbScript.Append("       + " & Chr(34) & " AND POItemDtl.ItemID = '" & Chr(34) & "+ GetValueByID('hdItemID_' + iRow) +" & Chr(34) & "' " & Chr(34) & " " & vbNewLine)
            sbScript.Append("       + " & Chr(34) & " AND POItemDtl.pRowID <> '" & Chr(34) & "+ sPOItemDtlRow +" & Chr(34) & "' " & Chr(34) & "; " & vbNewLine)
            sbScript.Append("   jsOpenHelp('910','','hdMoveCopyTnA_SelectedValue_' + iRow, 'btnMoveCopyTnA_OnHelpSelction_' + iRow, sVal, -1, 1, '', 0, ''+ sPOItemDtlRow +''); " & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -------------------------------------------------------------------------------------

            ' ---- New & Repeat PO TnA ------------------------------------------------------------
            sbScript.Append("function jsGeneratePOTnA_ViaAJAX(sPOItemDtlRow, iAction, iRow){" & vbNewLine)
            sbScript.Append("  if (AjaxObj == null) return;" & vbNewLine)
            sbScript.Append("  var sSep, sRtnVal, sStartDate, sEndDate, arrVal, sMsg; " & vbNewLine)
            sbScript.Append("  sSep = '" & Chr(7) & "'; " & vbNewLine)

            sbScript.Append("  sStartDate = GetValueByID('hdTnAGenerate_POEntryDt_' + iRow) " & vbNewLine)
            sbScript.Append("       + sSep + GetValueByID('hdTnAGenerate_POReceiptDt_' + iRow) " & vbNewLine)
            sbScript.Append("       + sSep + GetValueByID('hdTnAGenerate_BuyerPODt_' + iRow) " & vbNewLine)
            sbScript.Append("       + sSep + GetValueByID('hdTnAGenerate_SystemDt_' + iRow); " & vbNewLine)

            sbScript.Append("  sEndDate = GetValueByID('hdTnAGenerate_21_DeliveryDt_' + iRow) " & vbNewLine)
            sbScript.Append("       + sSep + GetValueByID('hdTnAGenerate_22_ConfirmDelDt_' + iRow) " & vbNewLine)
            sbScript.Append("       + sSep + GetValueByID('hdTnAGenerate_23_ShipTargetDt_' + iRow) " & vbNewLine)
            sbScript.Append("       + sSep + GetValueByID('hdTnAGenerate_25_ETD_' + iRow) " & vbNewLine)
            sbScript.Append("       + sSep + GetValueByID('hdTnAGenerate_23_ExFactoryDt_' + iRow); " & vbNewLine)

            sbScript.Append("  sRtnVal = AjaxObj.GeneratePOTnA_ViaAJAX(sPOItemDtlRow, sStartDate, sEndDate, iAction);" & vbNewLine)
            sbScript.Append("  if (sRtnVal == null || sRtnVal.value == null) sRtnVal = 'Count not Generate';" & vbNewLine)
            sbScript.Append("  else sRtnVal = sRtnVal.value; " & vbNewLine)

            sbScript.Append("  sEndDate= ''; sMsg ='';" & vbNewLine)
            sbScript.Append("  if(!IsBlank(sRtnVal)){ " & vbNewLine)
            sbScript.Append("       arrVal = sRtnVal.split('|'); " & vbNewLine)
            sbScript.Append("       sMsg = arrVal[0];" & vbNewLine)
            sbScript.Append("       if(arrVal.length > 1) sEndDate = arrVal[1];" & vbNewLine)
            sbScript.Append("  }" & vbNewLine)

            sbScript.Append("  jsSetControlAfterUpdate(iRow, sEndDate);" & vbNewLine)
            sbScript.Append("  jsErrorCode2Msg(iRow, sMsg);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -------------------------------------------------------------------------------------

            ' ---- Move & Copy TnA ----------------------------------------------------------------
            sbScript.Append("function jsMoveCopyTnA_ViaAJAX(iRow) {" & vbNewLine)
            sbScript.Append("   var arrVal, iAction, sSelectedValue, sEndDate, sMsg;" & vbNewLine)
            sbScript.Append("   iAction = getInteger(GetValueByID('hdPOTnAGenerateOption_' + iRow)); " & vbNewLine)
            sbScript.Append("   sSelectedValue = GetValueByID('hdMoveCopyTnA_SelectedValue_' + iRow);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdMoveCopyTnA_SelectedValue_' + iRow,'','');" & vbNewLine)
            sbScript.Append("   if(iAction < 3 ||IsBlank(sSelectedValue)) return;" & vbNewLine)
            sbScript.Append("   arrVal = sSelectedValue.split('|');" & vbNewLine)
            sbScript.Append("   if(arrVal.length < 2 || IsBlank(arrVal[0]) || IsBlank(arrVal[1])) return;" & vbNewLine)

            sbScript.Append("   sRtnVal = AjaxObj.MoveCopyTnA_ViaAJAX(arrVal[0], arrVal[1], iAction);" & vbNewLine)
            sbScript.Append("   if(sRtnVal == null || sRtnVal.value == null) sRtnVal = 'Could not Generate';" & vbNewLine)
            sbScript.Append("   else sRtnVal = sRtnVal.value; " & vbNewLine)

            sbScript.Append("  sEndDate= ''; sMsg ='';" & vbNewLine)
            sbScript.Append("  if(!IsBlank(sRtnVal)){ " & vbNewLine)
            sbScript.Append("       arrVal = sRtnVal.split('|'); " & vbNewLine)
            sbScript.Append("       sMsg = arrVal[0]; " & vbNewLine)
            sbScript.Append("       if(arrVal.length > 1) sEndDate = arrVal[1];" & vbNewLine)
            sbScript.Append("  }" & vbNewLine)

            sbScript.Append("   jsSetControlAfterUpdate(iRow, sEndDate); " & vbNewLine)
            sbScript.Append("   jsErrorCode2Msg(iRow, sMsg);" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -------------------------------------------------------------------------------------

            ' ---- Delete POTnA ------------------------------------------------------------------- 
            sbScript.Append("function jsDeletePOTnA(iRow){" & vbNewLine)
            sbScript.Append("  if (AjaxObj == null) return;" & vbNewLine)
            sbScript.Append("  var sRtnVal, sPOItemDtlRow, sMsg = ''; " & vbNewLine)
            sbScript.Append("  sPOItemDtlRow = GetValueByID('hdPOItemDtlID_' + iRow); " & vbNewLine)
            sbScript.Append("  if(IsBlank(sPOItemDtlRow)) return;" & vbNewLine)
            sbScript.Append("  sRtnVal = AjaxObj.DeletePOTnA_ViaAJAX(sPOItemDtlRow);" & vbNewLine)
            sbScript.Append("  if (sRtnVal == null || sRtnVal.value == null)" & vbNewLine)
            sbScript.Append("    sMsg = 'Could not Delete';" & vbNewLine)
            sbScript.Append("  else sMsg = sRtnVal.value; " & vbNewLine)
            sbScript.Append("  if(IsBlank(sMsg)){ jsSetControlAfterUpdate(iRow, ''); }" & vbNewLine)
            sbScript.Append("  jsErrorCode2Msg(iRow, sMsg);" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -------------------------------------------------------------------------------------

            ' ---- Set Control After Update ------------------------------------------------------- 
            sbScript.Append("function jsSetControlAfterUpdate(iRow, sEndDate){" & vbNewLine)
            sbScript.Append("   SetAttributeByID('dvTnAEndDate_' + iRow, 'html', 'display', ((IsBlank(sEndDate))? 'none' : '')); " & vbNewLine)
            sbScript.Append("   SetAttributeByID('dvTnAGenerate_' + iRow, 'html', 'display', ((IsBlank(sEndDate))? '' : 'none')); " & vbNewLine)
            sbScript.Append("   SetValueByID('spnPOTnADate_' + iRow, 'html', sEndDate); " & vbNewLine)
            If CommonFxn.User.ContactType < 1 Then
                sbScript.Append("   SetAttributeByID('imgPOTnAWizad_' + iRow, 'img', 'visibility', ((IsBlank(sEndDate))? 'hidden' : '')); " & vbNewLine)
            End If
            sbScript.Append("} " & vbNewLine)
            ' -------------------------------------------------------------------------------------

            ' ---- Error Message ------------------------------------------------------------------
            sbScript.Append("function jsErrorCode2Msg(iRow, sMsg) {" & vbNewLine)
            sbScript.Append("   SetValueByID('spnErrorMsg_' + iRow, 'html', sMsg);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('spnErrorMsg_' + iRow, 'html', 'display', (IsBlank(sMsg) ? 'none' : ''));" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            'sbScript.Append("function jsErrorCode2Msg(sMsg) {" & vbNewLine)
            'sbScript.Append("   SetValueByID('" & lblErrorMsg.ClientID & "', 'html', sMsg);" & vbNewLine)
            'sbScript.Append("   SetAttributeByID('" & lblErrorMsg.ClientID & "', 'html', 'visibility', (IsBlank(sMsg) ? 'hidden' : ''));" & vbNewLine)
            'sbScript.Append(" }" & vbNewLine)
            ' -------------------------------------------------------------------------------------

            '' ---- Save Values --------------------------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("      iLen = getInteger(GetValueByID('hdCheckBoxCountGenerateTnA'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("           oObj = GetObjectByID('chkGenerateTnASelect_' + i);" & vbNewLine)
            
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE PO.'); return; }" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)

            sbScript.Append("       SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)

            'sbScript.Append("       jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=" & strOptionID & "&EntryMode=55&StatusID='+iAction+'" & _
            '                        "&ReturnField=hdBulkUpdateAddParam&PostActionButton=" & btnBulkUpdate.ClientID & "', 'Genarate T n A...', 1, false, false, 360, 300);" & vbNewLine)
            
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            'sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            'sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            'sbScript.Append("   if (iAction == 101) " & vbNewLine)
            'sbScript.Append("       iLen = getInteger(GetValueByID('hdCheckBoxCountGenerateTnA'));" & vbNewLine)
            'sbScript.Append("   else " & vbNewLine)
            'sbScript.Append("       iLen = getInteger(GetValueByID('hdRowCount'));" & vbNewLine)

            'sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            'sbScript.Append("       if (iAction == 101) " & vbNewLine)
            'sbScript.Append("           oObj = GetObjectByID('chkGenerateTnASelect_' + i);" & vbNewLine)
            'sbScript.Append("       else " & vbNewLine)
            'sbScript.Append("           oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            'sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            'sbScript.Append("       " & vbNewLine)
            'sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            'sbScript.Append("   } // for " & vbNewLine)
            'sbScript.Append("   " & vbNewLine)

            'sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            'sbScript.Append("       alert('Please select at least ONE PO.'); return; }" & vbNewLine)

            'sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            'sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)

            'sbScript.Append("   if(iAction == 101) {    // Generate TnA Bulk" & vbNewLine)
            'sbScript.Append("       jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=" & strOptionID & "&EntryMode=55&StatusID='+iAction+'" & _
            '                        "&ReturnField=hdBulkUpdateAddParam&PostActionButton=" & btnBulkUpdate.ClientID & "', 'Genarate T n A...', 1, false, false, 360, 300);" & vbNewLine)
            'sbScript.Append("   }" & vbNewLine)
            'sbScript.Append("   else if(iAction == 50) {   // Get Cancellation Reason" & vbNewLine)
            'sbScript.Append("       jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=345&OptionID=" & strOptionID & "&CancelID=&CancelDs=" & _
            '                        "&ReturnField=hdBulkUpdateAddParam&PostActionButton=" & btnBulkUpdate.ClientID & "', 'Specify Cancellation Reason...', 1, false, false, 360, 250);" & vbNewLine)
            'sbScript.Append("   }" & vbNewLine)
            'sbScript.Append("   else {                      // - Hold; Close; Approve; Rework; Update CBM..." & vbNewLine)
            'sbScript.Append("       if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)
            'sbScript.Append("       SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            'sbScript.Append("   }" & vbNewLine)

            'sbScript.Append("   return;" & vbNewLine)
            'sbScript.Append("}" & vbNewLine)
            '' -------------------------------------------------------------------------------------

            ' ---- Add New PO ---------------------------------------------------------------------
            sbScript.Append("function AddPO() {" & vbNewLine)
            sbScript.Append("   window.open('POAddSelectPOType.aspx?OptionID=" & strOptionID & "&POTypes=" & strPOTypes & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -------------------------------------------------------------------------------------

            ' ---- Page Load ----------------------------------------------------------------------
            sbScript.Append("function pload() { " & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("   var objFrame =  GetObjectByID('ifrBody');" & vbNewLine)

            sbScript.Append("   if(objFrame != null) { " & vbNewLine)
            sbScript.Append("       objFrame.height = screen.availHeight - 330; " & vbNewLine)
            sbScript.Append("       objFrame.src = jRootPath + '/PO/PO/PO.aspx?OptionID=" & strOptionID & "&POTypes=" & strPOTypes & "&Paraminfo=" & strParamString & "'; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -------------------------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

            If Not String.IsNullOrEmpty(sbPageScript) Then
                sbPageScript = "<script type='text/javascript' language='javascript'>" & vbNewLine & sbPageScript & vbNewLine & "</script>"
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@PAGEJSScript" & Convert.ToString(Me.ClientID), sbPageScript.ToString(), False)
            End If
        End Sub
#End Region

    End Class

End Namespace
