Namespace BuyerEaseBH

    Partial Class POItemHelp
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet

        Public dtHdr, dtPOHdr As DataTable
        Public strOptionID, strVesselHdrID, strParam, strParamText, strParamString, arrParamString(), strCaptionConfigPrefix, strValue As String
        Public intPageSize, intSelectedPage, intTotalPages, intDtFormat, intShipperMode As Integer
        Public IsPOApprovalEnabled As Boolean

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
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strVesselHdrID = Trim(Request("HdrID"))
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intShipperMode = CommonFxn.ShipperMode(-1)
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

            ' -- Advance Search String -------------------------------------
            If Not Page.IsPostBack Then
                strParamString = LoadAdvanceSearchSettings("024", "", strParamText)
            Else
                If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
                If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            End If
            'strStyleID = Trim(Request("hdStyleID"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            ' --------------------------------------------------------------

            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------

            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
                End If
            Next

            dtPOHdr = FillData()
            Me.Title = "PO Item Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Public Function LoadAdvanceSearchSettings(ByVal strRepID As String, ByVal strUserID As String, ByRef sParamText As String) As String
            Dim strQry As String
            Dim ds As DataSet
            sParamText = ""

            If Trim(strUserID) = "" Then strUserID = CommonFxn.User.ID
            strQry = "Select ParamInfo, ParamText, MoreCriteria From UserSelectionConfig " & _
                " Where RepID = '" & strRepID & "' And UserID  = '" & strUserID & "' "
            ds = CommonFxn.GetData(strQry)

            If ds.Tables(0).Rows.Count < 1 Then Return ""
            sParamText = ds.Tables(0).Rows(0).Item("ParamText")

            Return Trim(ds.Tables(0).Rows(0).Item("ParamInfo"))
        End Function

#Region " Load Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue, strValue1 As String

            ' --- Load Initial Consolidation Details ----------------------------------
            strSql = " Select LRTeamID, ETD, ETA, ShipViaID, PortLoadingID, PortDischargeID, " & _
                " InDCDate, ActETA " & _
                " From VesselHeader " & _
                " Where pRowID = '" & strVesselHdrID & "' "

            ' -- Loading Data from POHdr ----------------------------------------------
            strSql &= "         " & Chr(253) & "            " & _
                " Select ISNULL(POHdr.pRowID,'') as PORowID, Convert( int, POHdr.POType) as POTypeID, " & _
                " ISNULL(gdPOLevel.MainDescr,'') As POLevelDescr,POHdr.ColorID as POColorID, " & _
                " ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr, " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " ISNULL(POHdr.IIPoNo,'') AS IIPoNo, POHdr.BuyerPODt,  POHdr.ReciptDate, " & _
                " POItem.DeliveryDt, POItem.ConfirmDelDt, ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt) As ShipTargetDt, " & _
                " POItem.ExFactory, POItem.ExtendedDt, POItem.InDCDate, POItem.InStoreDate, " & _
                " ISNULL((Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "                   Where DlyExtn.POItemHdrID = POItem.pRowID),0) As NoOfExtension, " & _
                " ISNULL(POItem.ExtendedDt,POItem.ConfirmDelDt) As LatestDelDt, " & _
                " ISNULL(POItem.ETD,ISNULL(POItem.ExtendedDt,POItem.ConfirmDelDt)) As ETD, " & _
                " POHdr.Status as Status, POItem.Status as ItemStatus, POHdr.OrderType, " & _
                " POItemStatus = dbo.fnPOItemStatus(POHdr.Status, POItem.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                " " & _
                " ISNULL(POHdr.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') As TeamDescr, ISNULL(teamCo.UserName,'') As teamCoOrdinator, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(umMR.UserName,'') As MR, " & _
                " ISNULL(POHdr.QRID,'') As QRID, ISNULL(umQR.UserName,'') As QR, " & _
                " ISNULL(POHdr.LRID,'') As LRID, ISNULL(umLR.UserName,'') As LR, " & _
                " ISNULL(POHdr.QPAID,'') As QPAID, ISNULL(umQPA.UserName,'') As QPA, " & _
                " POHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(POHdr.DeptID,'') As DeptID, ISNULL(gdDept.MainDescr,'') as Department, " & _
                " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as Buyer, " & _
                " ISNULL(POHdr.ShipTo,'') As ShipTo, ISNULL(AssoAddShip.DisplayName,'') as ShipToDescr, " & _
                " ISNULL(POHdr.BillTo,'') As BillTo, ISNULL(AssoAddBill.DisplayName,'') as BillToDescr, " & _
                " " & _
                " /* POHdr.VendorID,  ISNULL(Ven.DisplayName,'') as Vendor, */ " & _
                " VendorID = (Case When Convert(int, POHdr.POType) < 20 Then ISNULL(POHdr.VendorID,'') Else ISNULL(POHdr.CompanyID,'') End), " & _
                " Vendor = (Case When Convert(int, POHdr.POType) < 20 Then ISNULL(Ven.DisplayName,'') Else ISNULL(Co.DisplayName,'') End), " & _
                " ISNULL(POHdr.MerchID,'') As MerchID, ISNULL(Mer.DisplayName,'') as VendorContact, " & _
                " " & _
                " ISNULL(POItem.pRowID,'') As POItemHdrRowID, ISNULL(POItem.ItemID,'') As ItemID, " & _
                " ISNULL(Itm.ItemNo,'') As ItemNo, POItem.CustomerItemRef, POItem.CustomerItemRef2, POItem.ItemSet, " & _
                " POItem.Qty As OrderQty, ISNULL(POItem.CBM,0) As CBMPerUnit, ISNULL(POItem.Weight,0) As WeightPerUnit, " & _
                " " & _
                " ISNULL(POItem.ShipModeID,'') As ShipModeID, ISNULL(gdShip.MainDescr,'') as ShipModeDescr, ISNULL(GenS.MainDescr,'') as ShipmentTerm, " & _
                " ISNULL(POItem.PortofLoadingID,'') As PortofLoadingID, ISNULL(gdLoad.MainDescr,'') as PortofLoadingDescr, " & _
                " ISNULL(POItem.PortofDischargeID,'') As PortofDischargeID, ISNULL(gdDisc.MainDescr,'') as PortofDischargeDescr, " & _
                " ISNULL(POItem.Destination,'') As FinalDestinaton, " & _
                " CurrDescr = (Case When ISNULL(GenC.Abbrv,'') = '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                " ISNULL(GenPay.MainDescr,'') As PayTermDescr, ISNULL(GenP.MainDescr,'') As PriceTermDescr, ISNULL(GenSea.MainDescr,'') As SeasonDescr, " & _
                " " & _
                " ISNULL((Select SUM(n1.ShippedQty) From VesselPOItemDtl n1 Where n1.POItemHdrRowID = POItem.pRowID),0) as PlannedTD, " & _
                " ISNULL(POItem.ColorID,'') as ColorID, ISNULL(GenColor.MainDescr,'') as Color, 0 As removeFlag " & _
                " From POItemHdr POItem " & _
                " Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = POHdr.ShipTo " & _
                " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = POHdr.BillTo " & _
                " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
                " Left Join ItemMst Itm On Itm.pRowID = POItem.ItemID " & _
                " Left join GenMst gdShip On gdShip.pGenRowID = POItem.ShipModeID " & _
                " Left join GenMst gdLoad On gdLoad.pGenRowID = POItem.PortofLoadingID " & _
                " Left join GenMst gdDisc On gdDisc.pGenRowID = POItem.PortofDischargeID " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                " Left join GenMst GenColor On GenColor.pGenRowID = POItem.ColorID and GenColor.GenID = '010'" & _
                " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = POHdr.POLevelID " & _
                " Left Join GenMst GenPrjName On GenPrjName.pGenRowID = POHdr.ProjectName " & _
                " Left Join GenMst GenPOCatg On GenPOCatg.pGenRowID = POHdr.POCatgID " & _
                " Where (Convert(int,POHdr.Status) < 50 Or Convert(int,POHdr.Status) >= 70) And POItem.Status < 50 " & _
                "       And POItem.pRowID not in (Select n2.POItemHdrRowID From VesselPOItemDtl n2 " & _
                "                   Where n2.POItemHdrRowID = POItem.pRowID And n2.VesselHdrID = '" & strVesselHdrID & "' ) "

            If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "041") Then ' Any LR Invoice 
                strSql &= "       And POHdr.LRID in (Select n3.LRTeamID From VesselHeader n3 " & _
                    "                   Where n3.LRTeamID = POHdr.LRID And n3.pRowID = '" & strVesselHdrID & "' ) "
            End If

            If strList <> "" Then strSql &= " And " & strList

            ' -- Associate Check -----------------------------------------------
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " And POHdr.CustomerID = '" & Trim(CommonFxn.User.ContactID) & "' And (Convert(int, POHdr.POType) < 50) "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' And (Convert(int, POHdr.POType) < 20 Or Convert(int, POHdr.POType) > 50) "
            End If
            ' ------------------------------------------------------------------

            ' -- PO Types ------------------------------------------------------
            'strSql &= " And Convert(int, POHdr.POType) < 50 "
            'If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            '    strSql &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
            'End If
            ' ------------------------------------------------------------------

            ' -- Quick Search ----------------------------------------
            'Search from POHdr
            If Trim(txtSearch.Value) <> "" Then
                strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.IIPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 3), "'", "''") & "%' " & _
                    " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItem.ItemSet like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItem.CustomerItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItem.CustomerItemRef2 like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItem.VendorItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItem.UPCNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItem.CustomerItemDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItem.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                    "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                    "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                    "           Where POItemDtl.POItemHdrID = POItem.pRowID " & _
                    "               And ( itm.ItemNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                    "                   Or itm.ItemDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "                   Or gdP.MainDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "                   Or gdSC.MainDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "                   Or gdC.MainDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "                   ) " & _
                    "           ) " & _
                    " Or POItem.Destination like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or GenColor.MainDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   ) "
            End If
            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                    strSql &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 11, 12, 13, 14, 15, 17, 18
                    If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        strValue = "ISNULL(POItem.ETD,ISNULL(POItem.ExtendedDt,POItem.ConfirmDelDt))"
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        strValue = "ISNULL(POItem.ExtendedDt,POItem.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "POItem.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "POItem.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "POItem.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "POItem.DeliveryDt"
                    End If
                    strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 30, 31, 32, 33, 51, 52, 53, 56 ' Activity Target/Actual: 30/56 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                    strValue = IIf(Val(arrParamString(24)) < 50, "POTnA.EstimatedDt", "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)")
                    If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                    ElseIf InStr("--32--53--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                    ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                    Else
                        strValue1 = ""
                    End If

                    strSql &= " And POItem.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   Where POItemDtl.POItemHdrID = POItem.pRowID " & _
                        "       And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strSql &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(26))
                Case 0                  ' 0 - Open
                    strSql &= " And ( Convert(int, POHdr.Status) in (0,20,70) And ISNULL(POItem.Status,0) in (0,20) ) "

                Case 20                 ' 20 - On Hold
                    strSql &= " And ( (Convert(int, POHdr.Status) in (20) And ISNULL(POItem.Status,0) in (0,20) ) Or (Convert(int, POHdr.Status) in (0,20,70) And ISNULL(POItem.Status,0) = 20) ) "

                Case 50                  ' 50 - Cancelled
                    strSql &= " And ((POHdr.Status = '50' And ISNULL(POItem.Status,0) <> 65) Or ISNULL(POItem.Status,0) = 50) "

                Case 65                  ' 65 - Closed
                    strSql &= " And ( (POHdr.Status = '65' And ISNULL(POItem.Status,0) <> 50) Or ISNULL(POItem.Status,0) = 65) "


                Case 41        ' 41 - T & A not made
                    strSql &= " And POItem.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "   Where POItemDtl.POItemHdrID = POItem.pRowID " & _
                        "       And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
                        "  ) "
                    '' "       " & IIf(IsPOApprovalEnabled, "AND Convert(int, POHdr.Status) = 70", "") & " " & _

                Case 50, 51, 52, 53                     ' Activity Not done: 50 - Any Activity; 51 - Inline; 52 - Mid; 53 - Final
                    If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                    ElseIf InStr("--32--53--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                    ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                    Else
                        strValue1 = ""
                    End If

                    strSql &= " And POItem.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   Where POItemDtl.POItemHdrID = POItem.pRowID " & _
                        "       And POTnA.ActualDt is null " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case 78        ' 78 - Intial Consolidation not done
                    strSql &= " And POItem.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "                   Where vslItm.POItemHdrRowID = POItem.pRowID) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(27)) <> "" Then
                strSql &= " And POHdr.POLevelID = '" & Trim(arrParamString(27)) & "' "
            End If
            ' -- End - PO Level --------------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 12             ' 12 - Customer
                        strSql &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 13             ' 13 - Vendor
                        strSql &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 14             ' 14 - Team
                        strSql &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 21             ' 21 - Item
                        strSql &= " And ( POItem.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                            "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           Where POItemDtl.POItemHdrID = POItem.pRowID " & _
                            "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "           ) " & _
                            "   ) "
                    Case 22             ' 22 - Voyage
                        strSql &= " And ( POItem.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case Else           ' ALL
                        strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItem.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                            "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           Where POItemDtl.POItemHdrID = POItem.pRowID " & _
                            "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "           ) " & _
                            " Or POItem.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or GenColor.MainDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                            "   ) "
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            If Trim(arrParamString(81)) <> "" Then strSql &= " And (Case When Convert(int, POHdr.POType) < 50 Then ISNULL(POHdr.CustomerID,'') Else ISNULL(POHdr.CompanyID,'') End) " & _
                " " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            If Trim(arrParamString(83)) <> "" Then strSql &= " And POHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            If Trim(arrParamString(84)) <> "" Then strSql &= " And POHdr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            If Trim(arrParamString(85)) <> "" Then strSql &= " And (Case When Convert(int, POHdr.POType) < 50 Then ISNULL(POHdr.CustomerID,'') Else ISNULL(POHdr.CompanyID,'') End) " & _
                " in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

            ' Vendor; Vendor Contact; Vendor Country
            If Trim(arrParamString(82)) <> "" Then strSql &= " And (Case When Convert(int, POHdr.POType) < 20 Or Convert(int, POHdr.POType) > 50 Then ISNULL(POHdr.VendorID,'') Else ISNULL(POHdr.CompanyID,'') End) " & _
                " " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            If Trim(arrParamString(86)) <> "" Then strSql &= " And POHdr.MerchID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
            If Trim(arrParamString(87)) <> "" Then strSql &= " And (Case When Convert(int, POHdr.POType) < 20 Or Convert(int, POHdr.POType) > 50 Then ISNULL(POHdr.VendorID,'') Else ISNULL(POHdr.CompanyID,'') End) " & _
                " in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & " ) "

            ' Product Category
            If Trim(arrParamString(88)) <> "" Then strSql &= " And POItem.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where POItemDtl.POItemHdrID = POItem.pRowID " & _
                "   And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & " ) "

            ' Product
            If Trim(arrParamString(89)) <> "" Then strSql &= " And POItem.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where POItemDtl.POItemHdrID = POItem.pRowID " & _
                "   And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ") ") & " ) "

            ' Team; MR; QR; LR; QPA
            If Trim(arrParamString(90)) <> "" Then strSql &= " And POHdr.TeamID  " & IIf(InStr(Trim(LCase(arrParamString(90))), "null") > 0, " is null ", "in(" & Trim(arrParamString(90)) & ")")
            If Trim(arrParamString(91)) <> "" Then strSql &= " And POHdr.MRTeam " & IIf(InStr(Trim(LCase(arrParamString(91))), "null") > 0, " is null ", "in(" & Trim(arrParamString(91)) & ")")
            If Trim(arrParamString(92)) <> "" Then strSql &= " And POHdr.QRID " & IIf(InStr(Trim(LCase(arrParamString(92))), "null") > 0, " is null ", "in(" & Trim(arrParamString(92)) & ")")
            If Trim(arrParamString(93)) <> "" Then strSql &= " And POHdr.LRID " & IIf(InStr(Trim(LCase(arrParamString(93))), "null") > 0, " is null ", "in(" & Trim(arrParamString(93)) & ")")
            If Trim(arrParamString(94)) <> "" Then strSql &= " And POHdr.QPAID " & IIf(InStr(Trim(LCase(arrParamString(94))), "null") > 0, " is null ", "in(" & Trim(arrParamString(94)) & ")")

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            If Trim(arrParamString(95)) <> "" Then strSql &= " And POHdr.SeasonID  " & IIf(InStr(Trim(LCase(arrParamString(95))), "null") > 0, " is null ", "in(" & Trim(arrParamString(95)) & ")")
            If Trim(arrParamString(96)) <> "" Then strSql &= " And POHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(96))), "null") > 0, " is null ", "in(" & Trim(arrParamString(96)) & ")")
            If Trim(arrParamString(97)) <> "" Then strSql &= " And POHdr.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(97))), "null") > 0, " is null ", "in(" & Trim(arrParamString(97)) & ")")
            If Trim(arrParamString(98)) <> "" Then strSql &= " And POHdr.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(98))), "null") > 0, " is null ", "in(" & Trim(arrParamString(98)) & ")")
            If Trim(arrParamString(99)) <> "" Then strSql &= " And POHdr.ShipmentTerms " & IIf(InStr(Trim(LCase(arrParamString(99))), "null") > 0, " is null ", "in(" & Trim(arrParamString(99)) & ")")

            ' Ship Via
            If Trim(arrParamString(100)) <> "" Then strSql &= " And POItem.ShipModeID  " & IIf(InStr(Trim(LCase(arrParamString(100))), "null") > 0, " is null ", "in(" & Trim(arrParamString(100)) & ")")
            If Trim(arrParamString(101)) <> "" Then strSql &= " And POItem.PortOfLoadingID  " & IIf(InStr(Trim(LCase(arrParamString(101))), "null") > 0, " is null ", "in(" & Trim(arrParamString(101)) & ")")
            If Trim(arrParamString(102)) <> "" Then strSql &= " And POItem.PortOfDischargeID  " & IIf(InStr(Trim(LCase(arrParamString(102))), "null") > 0, " is null ", "in(" & Trim(arrParamString(102)) & ")")

            ' Size Group
            If Trim(arrParamString(103)) <> "" Then strSql &= " And POItem.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where POItemDtl.POItemHdrID = POItem.pRowID " & _
                "   And itm.SizeGroupID " & IIf(InStr(Trim(LCase(arrParamString(103))), "null") > 0, " is null ", "in(" & Trim(arrParamString(103)) & ") ")

            ' Project Name
            If Trim(arrParamString(104)) <> "" Then strSql &= " And POHdr.ProjectName " & IIf(InStr(Trim(LCase(arrParamString(104))), "null") > 0, " is null ", "in(" & Trim(arrParamString(104)) & ")")
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            ' --Order By---------------------------------------------
            strSql &= "Order By POHdr.pRowID Desc"
            ' --------------------------------------------------------
            DataSet = CommonFxn.GetData(strSql)
            dtHdr = DataSet.Tables(0)
            dtPOHdr = DataSet.Tables(1)
            FillData = dtPOHdr

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtPOHdr.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Function
        Public Sub FillGrid()
            Dim j, intI, intRow As Integer
            Dim strPOID, strValue, strValue2, strPORef, strItemRef, strItemBody, strTooltip As String
            Dim blnPORepeat, blnCoordination, blnSales As Boolean
            Dim dblValue As Double
            Dim dRow() As DataRow

            blnCoordination = dtPOHdr.Select("POTypeID < 20").Length > 0
            blnSales = dtPOHdr.Select("POTypeID > 20").Length > 0
            strCaptionConfigPrefix = "76~" & IIf(dtPOHdr.Select("POTypeID > 50").Length > 0, "31", "21") & "~"

            ' == Put Column Heading ===================================================================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td colspan='2' nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver BorderLeftSilver'>PO No.</td>")
            Response.Write("<td colspan='2' nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>Item<br />Reference</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>Order<br />Quantity</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>Planned<br>Till Date</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>Balance<br />To Load</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>Total<br />CBM</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>Total<br />Weight</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>Customer</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>" & IIf(blnCoordination And blnSales, "Exporter", IIf(blnSales, "Company", "Vendor")) & "</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>Team</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>Latest<br />" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & "</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopSilver'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & "</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightSilver BorderTopSilver'>Voyage</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            ' == Put Details ==========================================================================================

            strPOID = ""
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtPOHdr.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                ' -- Set Variables --------------------------------
                blnPORepeat = dtPOHdr.Rows(j).Item("PORowID") = Trim(strPOID)
                strParam = "PORowID = '" & dtPOHdr.Rows(j).Item("PORowID") & "' AND ItemStatus < 20 AND Status = " & IIf(IsPOApprovalEnabled, 70, 0) & " "
                dRow = dtPOHdr.Select(strParam)
                intRow = dRow.Length : strParam = ""
                For intI = 0 To dRow.Length - 1
                    strParam &= IIf(Trim(strParam) = "", "", "|") & dRow(intI).Item("POItemHdrRowID") _
                        & "~" & dRow(intI).Item("OrderQty") - dRow(intI).Item("PlannedTD")
                Next
                ' -------------------------------------------------

                ' ------ Build PO Ref -----------------------
                strPORef = IIf(Trim(dtPOHdr.Rows(j).Item("BuyerPONo")) = "", Trim(dtPOHdr.Rows(j).Item("IIPONo")), Trim(dtPOHdr.Rows(j).Item("BuyerPONo")))
                strCaptionConfigPrefix = "76~" & IIf(Val(dtPOHdr.Rows(j).Item("POTypeID")) > 50, "31", "21") & "~"
                ' -------------------------------------------

                ' ------ Build Item Ref ---------------------
                strItemRef = ""
                If Trim(dtPOHdr.Rows(j).Item("CustomerItemRef")) <> "" Then
                    strItemRef &= Trim(dtPOHdr.Rows(j).Item("CustomerItemRef"))
                ElseIf Trim(dtPOHdr.Rows(j).Item("ItemID")) = "" Then
                    strItemRef &= Trim(dtPOHdr.Rows(j).Item("ItemSet"))
                Else
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItemRef &= Trim(dtPOHdr.Rows(j).Item("ItemNo"))
                    Else
                        strItemRef &= FrontObject.removeZeros(dtPOHdr.Rows(j).Item("ItemNo"), 2)
                    End If
                End If
                If Trim(dtPOHdr.Rows(j).Item("Color")) <> "" Then strItemRef &= " (" & Trim(dtPOHdr.Rows(j).Item("Color")) & ")"
                ' -------------------------------------------

                ' ------ Build Tooltip Text -----------------
                strItemBody = ""
                If Trim(dtPOHdr.Rows(j).Item("BuyerPONo")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("BuyerPONo")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtPOHdr.Rows(j).Item("POTypeID")) > 50, "72~31~31", "72~21~21"))) & ":</b> " & Trim(dtPOHdr.Rows(j).Item("IIPONO")) & "<br />"
                strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtPOHdr.Rows(j).Item("PORowID")), 3) & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("ItemNo")), "'", "&#039;")
                Else
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtPOHdr.Rows(j).Item("ItemNo")), 2)), "'", "&#039;")
                End If
                If Trim(dtPOHdr.Rows(j).Item("Color")) <> "" Then strItemBody &= " (" & Replace(Trim(dtPOHdr.Rows(j).Item("Color")), "'", "&#039;") & ")"
                strItemBody &= "<br />"
                strItemBody &= "<br />"

                If dtPOHdr.Rows(j).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtPOHdr.Rows(j).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                If dtPOHdr.Rows(j).Item("POColorID") < 2 Then strItemBody &= "PO Color is <b> " & IIf(dtPOHdr.Rows(j).Item("POColorID") = 0, "Red", "Yellow") & "<b/><br />"
                If Trim(dtPOHdr.Rows(j).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Trim(dtPOHdr.Rows(j).Item("ProjectNameDescr")) & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Trim(dtPOHdr.Rows(j).Item("POLevelDescr")) & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>Category:</b> " & Trim(dtPOHdr.Rows(j).Item("POCategoryDescr")) & "<br />"
                If dtPOHdr.Rows(j).Item("Status") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>PO is " & IIf(dtPOHdr.Rows(j).Item("Status") = "65", "Closed", IIf(dtPOHdr.Rows(j).Item("Status") = "50", "Cancelled", IIf(dtPOHdr.Rows(j).Item("Status") = "70", "Approved", IIf(dtPOHdr.Rows(j).Item("Status") = "20", "On Hold", "In-progress")))) & "</b></span><br />"
                End If
                If dtPOHdr.Rows(j).Item("ItemStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>Item is " & IIf(dtPOHdr.Rows(j).Item("ItemStatus") = "65", "Closed", IIf(dtPOHdr.Rows(j).Item("ItemStatus") = "50", "Cancelled", IIf(dtPOHdr.Rows(j).Item("ItemStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
                End If
                strItemBody &= "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 65, "Closed", IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 50, "Cancel", IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 20, "On Hold", IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 10, "Not Ready", "")))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                Response.Write("<tr>")

                'PO No.
                If Not blnPORepeat Then
                    strValue = FrontObject.PurchaseOrderStatus(Val(dtPOHdr.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                    strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPOHdr.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)

                    Response.Write("<td " & strTooltip & " rowspan='" & intRow & "' nowrap align='left' valign='top' class='BorderLeftSilver BorderTop questext2 XXSmall'>")
                    Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                    Response.Write("</td>")

                    Response.Write("<td " & strTooltip & " rowspan='" & intRow & "' nowrap align='left' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                    If Trim(strParam) <> "" Then Response.Write("<a class='AncHomePage'  href='javascript:selectme(" & Chr(34) & strParam & Chr(34) & ")'>")
                    Response.Write(strPORef & "</a>&nbsp;</td>")
                End If

                'Item Status
                strValue = FrontObject.PurchaseOrderStatus(Val(dtPOHdr.Rows(j).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPOHdr.Rows(j).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderTop questext2 XXSmall'>")
                Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Response.Write("</td>")

                'Item Reference
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                If Trim(strParam) <> "" Then Response.Write("<a class='AncHomePage'  href='javascript:selectme(" & Chr(34) & Trim(dtPOHdr.Rows(j).Item("POItemHdrRowID")) & "~" & dtPOHdr.Rows(j).Item("OrderQty") - dtPOHdr.Rows(j).Item("PlannedTD") & Chr(34) & ")'>")
                Response.Write(strItemRef & "</a>&nbsp;</td>")

                'Ordered Qty
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtOrderQty' name='txtOrderQty' value='" & Format(dtPOHdr.Rows(j).Item("OrderQty"), "##0") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right;cursor:pointer' onclick='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(dtPOHdr.Rows(j).Item("POItemHdrRowID")) & Chr(34) & "," & Chr(34) & Trim(dtPOHdr.Rows(j).Item("PORowID")) & Chr(34) & ")' />")
                Response.Write("</td>")

                ' Planned Qty
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtPlannedTD' name='txtPlannedTD' value='" & Format(dtPOHdr.Rows(j).Item("PlannedTD"), "###") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' Balance To Load
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtBalance' name='txtBalance' value='" & Format(dtPOHdr.Rows(j).Item("OrderQty") - dtPOHdr.Rows(j).Item("PlannedTD"), "##0") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' CBM
                dblValue = (dtPOHdr.Rows(j).Item("OrderQty") - dtPOHdr.Rows(j).Item("PlannedTD")) * dtPOHdr.Rows(j).Item("CBMPerUnit")
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtTotalCBM' name='txtTotalCBM' value='" & IIf(dblValue > 0, Format(dblValue, "##0.000"), "") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' Weight
                dblValue = (dtPOHdr.Rows(j).Item("OrderQty") - dtPOHdr.Rows(j).Item("PlannedTD")) * dtPOHdr.Rows(j).Item("WeightPerUnit")
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtTotalWeight' name='txtTotalWeight' value='" & IIf(dblValue > 0, Format(dblValue, "##0.000"), "") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(dtPOHdr.Rows(j).Item("MR")) <> "" Then strItemBody &= "<b>M R:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("MR")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("Buyer")) <> "" Then strItemBody &= "<b>Buyer:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("Buyer")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("VendorContact")) <> "" Then strItemBody &= "<b>Vendor Contact:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("VendorContact")), "'", "&#039;") & "<br />"
                strItemBody &= "<br />"

                If Trim(dtPOHdr.Rows(j).Item("TeamDescr")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & ":</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("TeamDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("TeamCoOrdinator")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & ":</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("TeamCoOrdinator")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("LR")) <> "" Then strItemBody &= "<b>L R:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("LR")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("QR")) <> "" Then strItemBody &= "<b>Q R:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("QR")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("QPA")) <> "" Then strItemBody &= "<b>Q P A:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("QPA")), "'", "&#039;") & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                If Trim(dtPOHdr.Rows(j).Item("ShipToDescr")) <> "" Then strItemBody &= "<b>Ship To:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("ShipToDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("BillToDescr")) <> "" Then strItemBody &= "<b>Bill To:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("BillToDescr")), "'", "&#039;") & "<br />"

                If Trim(dtPOHdr.Rows(j).Item("SeasonDescr")) <> "" Then strItemBody &= "<b>Season:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("SeasonDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("PayTermDescr")) <> "" Then strItemBody &= "<b>Payment Terms:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("PayTermDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("PriceTermDescr")) <> "" Then strItemBody &= "<b>Price Terms:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("PriceTermDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("CurrDescr")) <> "" Then strItemBody &= "<b>Currency:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("CurrDescr")), "'", "&#039;") & "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 65, "Closed", IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 50, "Cancel", IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 20, "On Hold", IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 10, "Not Ready", "")))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                'Customer
                If Not blnPORepeat Then
                    strValue = Trim(dtPOHdr.Rows(j).Item("Customer"))
                    If Trim(dtPOHdr.Rows(j).Item("Buyer")) & Trim(dtPOHdr.Rows(j).Item("Department")) <> "" Then
                        strValue &= "<br /><span class='questext2 XXSmall'>("
                        If Trim(dtPOHdr.Rows(j).Item("Buyer")) <> "" Then strValue &= Trim(dtPOHdr.Rows(j).Item("Buyer"))
                        If Trim(dtPOHdr.Rows(j).Item("Buyer")) <> "" And Trim(dtPOHdr.Rows(j).Item("Department")) <> "" Then strValue &= ", "
                        If Trim(dtPOHdr.Rows(j).Item("Department")) <> "" Then strValue &= Trim(dtPOHdr.Rows(j).Item("Department"))
                        strValue &= ")</span>"
                    End If
                    Response.Write("<td " & strTooltip & " rowspan='" & intRow & "' nowrap align='left' valign='top' class='BorderTop BorderRight questext2'>")
                    Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtPOHdr.Rows(j).Item("PORowID")) & Chr(34) & ")'>")
                    Response.Write(strValue)
                    Response.Write("</a>&nbsp;</td>")
                End If

                'Vendor
                If Not blnPORepeat Then
                    strValue = Trim(dtPOHdr.Rows(j).Item("Vendor"))
                    If Trim(dtPOHdr.Rows(j).Item("VendorContact")) <> "" Then
                        strValue &= "<br /><span class='questext2 XXSmall'>(" & Trim(dtPOHdr.Rows(j).Item("VendorContact")) & ")</span>"
                    End If
                    Response.Write("<td " & strTooltip & " rowspan='" & intRow & "' nowrap align='left' valign='top' class='BorderTop BorderRight questext2'>")
                    Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtPOHdr.Rows(j).Item("PORowID")) & Chr(34) & ")'>")
                    Response.Write(strValue)
                    Response.Write("</a>&nbsp;</td>")
                End If

                ' Team
                If Not blnPORepeat Then
                    strValue = Trim(dtPOHdr.Rows(j).Item("TeamDescr"))
                    If Trim(dtPOHdr.Rows(j).Item("MR")) <> "" Then strValue &= "<br /><span class='questext2 XXSmall'>M R: " & Trim(dtPOHdr.Rows(j).Item("MR")) & "</span>"
                    If Trim(dtPOHdr.Rows(j).Item("QR")) <> "" Then strValue &= "<br /><span class='questext2 XXSmall'>Q R: " & Trim(dtPOHdr.Rows(j).Item("QR")) & "</span>"
                    Response.Write("<td " & strTooltip & " rowspan='" & intRow & "' nowrap align='left' valign='top' class='BorderRight BorderTop BorderRight questext2'>")
                    Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtPOHdr.Rows(j).Item("PORowID")) & Chr(34) & ")'>")
                    Response.Write(strValue)
                    Response.Write("</a>&nbsp;</td>")
                End If

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Not IsDBNull(dtPOHdr.Rows(j).Item("ExtendedDt")) Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>" & FrontObject.ConvertInt2String(dtPOHdr.Rows(j).Item("NoOfExtension")) & " Extention:</b> " _
                    & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("ExtendedDt"), intDtFormat, True, False) _
                    & "</span><br />"
                End If
                If Not IsDBNull(dtPOHdr.Rows(j).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("ETD"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPOHdr.Rows(j).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("ShipTargetDt"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPOHdr.Rows(j).Item("ConfirmDelDt")) Then
                    strItemBody &= "<span " & IIf(IsDBNull(dtPOHdr.Rows(j).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
                End If
                If Not IsDBNull(dtPOHdr.Rows(j).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("ExFactory"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPOHdr.Rows(j).Item("DeliveryDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("DeliveryDt"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPOHdr.Rows(j).Item("InDCDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("InDCDate"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPOHdr.Rows(j).Item("InStoreDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("InStoreDate"), intDtFormat, True, False) & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                If Trim(dtPOHdr.Rows(j).Item("ShipModeDescr")) <> "" Then strItemBody &= "<b>Ship Via:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("ShipModeDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("ShipmentTerm")) <> "" Then strItemBody &= "<b>Ship Term:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("ShipmentTerm")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("PortofLoadingDescr")) <> "" Then strItemBody &= "<b>Port of Loading:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("PortofLoadingDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("PortofDischargeDescr")) <> "" Then strItemBody &= "<b>Port of Discharge:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("PortofDischargeDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPOHdr.Rows(j).Item("FinalDestinaton")) <> "" Then strItemBody &= "<b>Final Desitinition:</b> " & Replace(Trim(dtPOHdr.Rows(j).Item("FinalDestinaton")), "'", "&#039;") & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 65, "Closed", IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 50, "Cancel", IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 20, "On Hold", IIf(dtPOHdr.Rows(j).Item("POItemStatus") = 10, "Not Ready", "")))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                ' Confirm Del Date
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderTop BorderRight questext2 XXSmall'>")
                Response.Write("<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtPOHdr.Rows(j).Item("LatestDelDt"), dtHdr.Rows(0).Item("ETD")) < 0, "ErrorMessage", "questext2") & "' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & Trim(dtPOHdr.Rows(j).Item("POItemHdrRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtPOHdr.Rows(j).Item("PORowID")) & Chr(34) & ")'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("LatestDelDt"), intDtFormat, True))
                Response.Write("</a></span>&nbsp;</td>")

                ' Ex-Factory Date
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderTop BorderRight questext2 XXSmall'>")
                Response.Write("<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtPOHdr.Rows(j).Item("ExFactory"), dtHdr.Rows(0).Item("ETD")) < 0, "ErrorMessage", "questions") & "' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & Trim(dtPOHdr.Rows(j).Item("POItemHdrRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtPOHdr.Rows(j).Item("PORowID")) & Chr(34) & ")'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("ExFactory"), intDtFormat, True))
                Response.Write("</a></span>&nbsp;</td>")

                'In-DC Date
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderTop BorderRight questext2 XXSmall'>")
                Response.Write("<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtPOHdr.Rows(j).Item("InDCDate"), dtHdr.Rows(0).Item("InDcDate")) < 0, "ErrorMessage", "questions") & "' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & Trim(dtPOHdr.Rows(j).Item("POItemHdrRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtPOHdr.Rows(j).Item("PORowID")) & Chr(34) & ")'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("InDcDate"), intDtFormat, True))
                Response.Write("</a></span>&nbsp;</td>")

                'In-Store Date
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderTop BorderRight questext2 XXSmall'>")
                Response.Write("<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtPOHdr.Rows(j).Item("InStoreDate"), dtHdr.Rows(0).Item("ActETA")) < 0, "ErrorMessage", "questions") & "' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & Trim(dtPOHdr.Rows(j).Item("POItemHdrRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtPOHdr.Rows(j).Item("PORowID")) & Chr(34) & ")'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(j).Item("InStoreDate"), intDtFormat, True))
                Response.Write("</a></span>&nbsp;</td>")

                ' Voyage
                strValue = ""
                If Trim(dtPOHdr.Rows(j).Item("PortofLoadingDescr")) <> "" Then
                    strValue &= "<span class='" & IIf(Trim(dtPOHdr.Rows(j).Item("PortofLoadingID")) <> Trim(dtHdr.Rows(0).Item("PortLoadingID")), "ErrorMessage", "questext2") & " XXSmall'>From " & Trim(dtPOHdr.Rows(j).Item("PortofLoadingDescr")) & "&nbsp;</span>"
                End If
                If Trim(dtPOHdr.Rows(j).Item("PortofDischargeDescr")) <> "" Then
                    strValue &= "<span class='" & IIf(Trim(dtPOHdr.Rows(j).Item("PortofDischargeID")) <> Trim(dtHdr.Rows(0).Item("PortDischargeID")), "ErrorMessage", "questext2") & " XXSmall'>To " & Trim(dtPOHdr.Rows(j).Item("PortofDischargeDescr")) & "&nbsp;</span>"
                End If
                If Trim(dtPOHdr.Rows(j).Item("ShipModeDescr")) <> "" Then
                    strValue &= "<span class='" & IIf(Trim(dtPOHdr.Rows(j).Item("ShipModeID")) <> Trim(dtHdr.Rows(0).Item("ShipViaID")), "ErrorMessage", "questext2") & " XXSmall'>Via " & Trim(dtPOHdr.Rows(j).Item("ShipModeDescr")) & "&nbsp;</span>"
                End If
                Response.Write("<td " & strTooltip & " align='left' valign='top' class='BorderRightSilver BorderTop BorderRight'>")
                Response.Write(strValue)
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")

                strPOID = Trim(dtPOHdr.Rows(j).Item("PORowID"))
            Next
                Response.Write("<tr><td class='NinePX BorderTopSilver ' colspan='17'>&nbsp;</td></tr>")
                Response.Write("</table>")
        End Sub
        Public Sub OldFillGrid()
            Dim strQry, strPORowID, strSetRowID, strAnchorPO, strAnchorPOItem As String
            Dim blnPORepeat, blnSetRepeat As Boolean
            Dim i, intLoop As Integer
            Dim dr() As DataRow
            Dim dtPOItemHdr As DataTable

            If IsNothing(dtPOHdr) Then Exit Sub
            If dtPOHdr.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td rowspan=2 valign=middle align=center class='silver Bold XXSmall BorderLeftWhite BorderRightWhite GroupBorderTop'>PO No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite GroupBorderTop' colspan='9'>Item Details</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite GroupBorderTop' colspan='7'>PO Details</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item<br>Reference</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Order Qty</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Shipped Qty</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Balance Qty</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Confirm Delivery<br>Date</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Ex-Factory</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Ship Via</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Port of Loading</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Port of Discharge</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Customer</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Department</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Vendor</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Contact Person</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Buyer</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Ship To</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Bill To</td>")
            Response.Write("</tr>")

            strPORowID = ""
            strParam = ""

            For intLoop = 0 To dtPOHdr.Rows.Count - 1
                strQry = " Select ISNULL(Hdr.pRowID,'') as POItemHdrRowID, " & _
                    " POHdr.pRowID AS POID, ISNULL(Hdr.ItemSet,'') As ItemSet, " & _
                    " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, " & _
                    " ISNULL(Hdr.Qty,0) As Qty, " & _
                    " ISNULL((Select Sum(ShippedQty) from VesselPOItemDtl " & _
                    "       Where POItemHdrRowID = Hdr.pRowID),0) as ShippedQty, " & _
                    " Hdr.DeliveryDt, Hdr.ConfirmDelDt, Hdr.ExFactory, " & _
                    " ISNULL(gd.MainDescr, '') ShipVia, ISNULL(gmLoad.MainDescr, '') PortofLoading, " & _
                    " ISNULL(gmDisc.MainDescr, '') PortofDischarge, ISNULL(Hdr.Status,0) as Status " & _
                    " From POHdr " & _
                    " Left Join POItemHdr Hdr on Hdr.POID = POHdr.pRowID " & _
                    " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
                    " Left join GenMst gd On gd.pGenRowID = Hdr.ShipModeID " & _
                    " Left join GenMst gmLoad On gmLoad.pGenRowID = Hdr.PortofLoadingID " & _
                    " Left join GenMst gmDisc On gmDisc.pGenRowID = Hdr.PortofDischargeID " & _
                    " Where POHdr.pRowID = '" & dtPOHdr.Rows(intLoop).Item("PORowID") & "' " & _
                    " And Hdr.pRowID not in (Select pRowID from POItemHdr " & _
                    "       Where (Select Sum(ShippedQty) from VesselPOItemDtl  " & _
                    "                Where POItemHdrRowID = Hdr.pRowID) >= Qty " & _
                    "       And pRowID = Hdr.pRowID) " & _
                    " Order By Hdr.pRowID "

                DataSet = CommonFxn.GetData(strQry)
                dtPOItemHdr = DataSet.Tables(0)
                strSetRowID = ""

                For i = 0 To dtPOItemHdr.Rows.Count - 1
                    blnPORepeat = dtPOHdr.Rows(intLoop).Item("PORowID") = Trim(strPORowID)
                    blnSetRepeat = dtPOItemHdr.Rows(i).Item("POItemHdrRowID") = Trim(strSetRowID)

                    If strPORowID <> dtPOItemHdr.Rows(i).Item("POID") Then
                        strParam = ""
                        strParam = dtPOItemHdr.Rows(i).Item("POItemHdrRowID")
                        dr = dtPOItemHdr.Select("POID='" & dtPOItemHdr.Rows(i).Item("POID") & "'")
                        Dim intI As Integer
                        For intI = 0 To dr.Length - 1
                            If intI <> 0 Then
                                strParam = strParam & "~" & dr(intI).Item("POItemHdrRowID")
                            End If
                        Next
                    End If

                    strAnchorPO = "javascript:selectme(" & Chr(34) & strParam & Chr(34) & "," & Chr(34) & Trim(dtPOHdr.Rows(intLoop).Item("PORowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"

                    If Trim(dtPOItemHdr.Rows(i).Item("POItemHdrRowID")) = "" Then
                        strAnchorPOItem = strAnchorPO
                    Else
                        strParam = dtPOItemHdr.Rows(i).Item("POItemHdrRowID")
                        strAnchorPOItem = "javascript:selectme(" & Chr(34) & strParam & Chr(34) & "," & Chr(34) & Trim(dtPOHdr.Rows(intLoop).Item("PORowID")) & Chr(34) & "," & Chr(34) & dtPOItemHdr.Rows(i).Item("POItemHdrRowID") & Chr(34) & ")"
                    End If

                    Response.Write("<tr>")

                    ' PO No
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<a class='AncHomePage'  href='" & strAnchorPO & "'>" & IIf(Trim(dtPOHdr.Rows(intLoop).Item("BuyerPONo")) = "", FrontObject.removeZeros(Trim(dtPOHdr.Rows(intLoop).Item("PONo")), 3), Trim(dtPOHdr.Rows(intLoop).Item("PONo"))) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Item Reference
                    Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " GroupBorderTop") & "'>")
                    Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>")
                    Response.Write(" " & IIf(Trim(dtPOItemHdr.Rows(i).Item("CustomerItemRef")) = "", Trim(dtPOItemHdr.Rows(i).Item("ItemSet")), Trim(dtPOItemHdr.Rows(i).Item("CustomerItemRef"))) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Ordered Qty
                    Response.Write("<td align=right valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>&nbsp;")
                    If Not blnSetRepeat Then Response.Write("<span class='questext2'>" & Format(dtPOItemHdr.Rows(i).Item("Qty"), "##,###.##") & "</span>")
                    Response.Write("</td>")

                    ' Shipped Qty
                    Response.Write("<td align=right valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>&nbsp;")
                    If Not blnSetRepeat Then Response.Write("<span class='questext2'>" & Format(dtPOItemHdr.Rows(i).Item("ShippedQty"), "##,###.##") & "</span>")
                    Response.Write("</td>")

                    ' Balance Qty
                    Response.Write("<td align=right valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>&nbsp;")
                    If Not blnSetRepeat Then Response.Write("<span class='questext2' style='color:red'>" & Format(dtPOItemHdr.Rows(i).Item("Qty") - dtPOItemHdr.Rows(i).Item("ShippedQty"), "##,###.##") & "</span>")
                    Response.Write("</td>")

                    'Confirm Delivery Date
                    Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>")
                    If Not blnSetRepeat And Not IsDBNull(dtPOItemHdr.Rows(i).Item("ConfirmDelDt")) Then
                        Response.Write("<span class='questext2'>" & Format(dtPOItemHdr.Rows(i).Item("ConfirmDelDt"), "MMM/d/yyyy") & "</span>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Ex-Factory
                    Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>")
                    If Not blnSetRepeat And Not IsDBNull(dtPOItemHdr.Rows(i).Item("ExFactory")) Then
                        Response.Write("<span class='questext2'>" & Format(dtPOItemHdr.Rows(i).Item("ExFactory"), "MMM/d/yyyy") & "</span>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' ShipVia
                    Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>")
                    If Not blnSetRepeat Then Response.Write("<span class='questext2'>" & Trim(dtPOItemHdr.Rows(i).Item("Shipvia")) & "</span>")
                    Response.Write("&nbsp;</td>")

                    ' Port of Loading
                    Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>")
                    If Not blnSetRepeat Then Response.Write("<span class='questext2'>" & Trim(dtPOItemHdr.Rows(i).Item("PortofLoading")) & "</span>")
                    Response.Write("&nbsp;</td>")

                    ' Port of Discharge
                    Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>")
                    If Not blnSetRepeat Then Response.Write("<span class='questext2'>" & Trim(dtPOItemHdr.Rows(i).Item("PortofDischarge")) & "</span>")
                    Response.Write("&nbsp;</td>")

                    ' Customer
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<span class='questext2'>" & Trim(dtPOHdr.Rows(intLoop).Item("Customer")) & "</span>")
                    Response.Write("&nbsp;</td>")

                    ' Department
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<span class='questext2'>" & Trim(dtPOHdr.Rows(intLoop).Item("Department")) & "</span>")
                    Response.Write("&nbsp;</td>")

                    ' Vendor
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<span class='questext2'>" & Trim(dtPOHdr.Rows(intLoop).Item("Vendor")) & "</span>")
                    Response.Write("&nbsp;</td>")

                    ' VendorContact
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<span class='questext2'>" & Trim(dtPOHdr.Rows(intLoop).Item("VendorContact")) & "</span>")
                    Response.Write("&nbsp;</td>")

                    ' Buyer
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<span class='questext2'>" & Trim(dtPOHdr.Rows(intLoop).Item("Buyer")) & "</span>")
                    Response.Write("&nbsp;</td>")

                    ' Ship To
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<span class='questext2'>" & Trim(dtPOHdr.Rows(intLoop).Item("ShipToDescr")) & "</span>")
                    Response.Write("&nbsp;</td>")

                    ' Bill To
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<span class='questext2'>" & Trim(dtPOHdr.Rows(intLoop).Item("BillToDescr")) & "</span>")
                    Response.Write("&nbsp;</td>")

                    strSetRowID = Trim(dtPOItemHdr.Rows(i).Item("POItemHdrRowID"))
                    strPORowID = Trim(dtPOHdr.Rows(intLoop).Item("PORowID"))
                Next
            Next
            Response.Write("<tr><td class='FourPX GroupBorderTop' colspan='17'>&nbsp;</td></tr>")
            Response.Write("</Table>")
        End Sub
#End Region

#Region " Server Click "
        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('POITEMHELP', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------     

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
