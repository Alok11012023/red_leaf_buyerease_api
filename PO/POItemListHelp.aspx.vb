Namespace BuyerEaseBH

    Partial Class POItemListHelp
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet
        Public dtQRHdr, dtPODtl As DataTable
        Public POFxn As POClass
        Public DicCapFxn As DictionaryCaption

        Public strOptionID, strGroupHdrID, strNewGroupHdrID, strActivityID, strItemTypeID, strPOTypeID, _
                    strPOItemDtlRowID, arrParamString(), strParamString, strParamText, sValue As String
        Public intInspectionMode, intDtFormat As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnRefresh, IsPOApprovalEnabled, blnCurrentDt As Boolean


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
            Ajax.Utility.RegisterTypeForAjax(GetType(POItemListHelp))

            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn, DicCapFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strGroupHdrID = Trim(Request("GroupHdrID"))

            strParamString = Trim(Request("ParamInfo"))
            strPOItemDtlRowID = Trim(Request("POItemDtlRowID"))
            strActivityID = Trim(Request("ActivityID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.GLogin)
            End If
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
            intInspectionMode = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionMode, IIf(Trim(strActivityID) <> "", Trim(strActivityID), FrontCommon.InspectionActivityGroup.Final))

            ' -- Advance Search String -----------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSELECTedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------
            If Trim(strGroupHdrID) <> "" Then btnSaveData.Attributes.Add("onclick", "return SaveCheckBoxValue()")
            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtPODtl = FillDetail()
            DicCapFxn.LoadDictionaryCaption("51")
            Me.Title = "PO Item Details"
            btnSearchGo.Value = "Go"
            btnSaveData.Value = "Select"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub

#Region " Load & Display PO Data "
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strValue, strValue1 As String
            strQry = BaseQuery()

            If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2"
            If Trim(strProcRange) <> "" Then strQry &= " And POItemDtl.pRowID+'|'+gActivity.pGenRowID in (" & strProcRange & ") "

            If Trim(txtSearch.Value) <> "" Then
                strQry &= " And ( POHdr.BuyerPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.IIPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(FrontObject.removeZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                    " Or DtlItm.ItemNo like '%" & Replace(FrontObject.removeZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                    " Or DtlItm.ItemBriefDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItemHdr.UPCNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(shMR.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " ) "
            End If

            ' == Advance Search ============================================================================
            ' -- PO Types --------------------------------------------
            If Val(arrParamString(22)) > 0 Then
                If Val(arrParamString(22)) = 1 Then
                    strQry &= " And Convert(int, POHdr.POType) <= 1 "
                Else
                    strQry &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
                End If
            End If
            strValue = ""
            If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("SOTypes"))
            If Trim(strValue) <> "" And Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= ", "
            If Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("POTypes"))
            If Trim(strValue) <> "" Then strQry &= " And Convert(int, POHdr.POType) in (" & Trim(strValue) & ") "
            ' -- End - PO Types --------------------------------------

            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                    strQry &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 11, 12, 13, 14, 15, 17, 18
                    If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "POItemHdr.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "POItemHdr.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "POItemHdr.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "POItemHdr.DeliveryDt"
                    End If
                    strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 8      'Target Date
                    strQry &= " And POTnA.EstimatedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, POTnA.EstimatedDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------


            ' -- Order Type ------------------------------------------
            If Val(arrParamString(27)) > 0 Then strQry &= " And POHdr.OrderType = " & (Val(arrParamString(27)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(29)) <> "" Then strQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(29)) & "' "
            ' -- End - PO Level --------------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            "   ) "

                    Case 12             ' 12 - Customer
                        strQry &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " ) "

                    Case 13             ' 13 - Vendor
                        strQry &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 21             ' 21 - Item
                        strQry &= " And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or DtlItm.ItemBriefDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.pRowID in (SELECT POItemDtl.POItemHdrID From POItemDtl " & _
                            "           INNER JOIN ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           INNER JOIN GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           INNER JOIN GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           INNER JOIN GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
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
                        strQry &= " And ( POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "   ) "

                    Case Else           ' ALL
                        strQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or DtlItm.ItemBriefDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                            " Or POItemHdr.pRowID in (SELECT POItemDtl.POItemHdrID From POItemDtl " & _
                            "           INNER JOIN ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           INNER JOIN GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           INNER JOIN GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           INNER JOIN GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "           ) " & _
                            " Or POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            If Trim(strGroupHdrID) = "" Then     ' Criteria from QR Nav
                ' Customer; Buyer; Department; Customer Country
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
                strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (SELECT aAddr.AssoID From AssoAddress aAddr " & _
                    " WHERE aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE## )")

                ' Vendor; Vendor Contact; Vendor Country
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
                strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (SELECT aAddr.AssoID From AssoAddress aAddr " & _
                    " WHERE aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

                ' MR; QR;
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(91)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(92)))
            End If

            ' Product Category
            strQry &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(88)), "DtlItm.ProdID IN (SELECT gdProd.pGenRowID FROM GenMst gdProd " & _
                " INNER JOIN GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " WHERE gdProd.pGenRowID = DtlItm.ProdID ##WHERE## )")

            ' Product
            strQry &= FrontObject.GetMultiSelectionHelp("DtlItm.ProdID", Trim(arrParamString(89)))

            ' Team; LR; QPA
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(90)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(93)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(94)))

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(95)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(96)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(97)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(98)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(99)))

            ' Ship Via
            strQry &= FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID ", Trim(arrParamString(100)))
            strQry &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(101)))
            strQry &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(102)))

            ' Project Name
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(103)))
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            strQry = " SELECT v.CustomerID, v.Customer, v.VendorID, v.Vendor, " & _
                " v.MRTeam, v.MR, " & _
                " v.POID, v.PONO, v.BuyerPODt, v.IIPONo, v.ReciptDate, v.HotStatus, v.POStatus, " & _
                " v.POHdrRowID, v.PODtlRowID, v.ItemStatus, v.POItemStatus, v.POType, " & _
                " v.SetItemID, v.ItemID, v.ItemSet, v.SetNo, v.ItemNo, v.ItemBriefDescr, " & _
                " v.CustomerItemRef, v.CustomerItemRef2, v.VendorItemRef, v.ColorDescr, v.ColorDescrDtl, " & _
                " v.OrderQty, " & _
                " v.DeliveryDt, v.ConfirmDelDt, v.ShipTargetDt, v.ExFactory, v.ExtendedDt, v.LatestDelDt, v.ETD " & _
                " FROM (" & strQry & ") v " & _
                " WHERE 1=1" & _
                " ORDER BY v.ItemID, v.CustomerID, v.VendorID, v.POID, ISNULL(v.ExtendedDt,v.DeliveryDt), v.POHdrRowID, v.PODtlRowID "
            DataSet = CommonFxn.GetData(strQry)
            FillDetail = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Function

        Private Function BaseQuery() As String
            Dim strQry As String
            '------------Load PO Item details------------------------
            strQry = " SELECT DISTINCT ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As PONO, " & _
                " ISNULL(POHdr.POType,'') as POType, ISNULL(POHdr.IIPONo,'') As IIPONo, ISNULL(POHdr.pRowID,'') As POID, " & _
                " POHdr.OrderType, POHdr.Status POStatus, POItemHdr.Status As ItemStatus, " & _
                " POItemStatus = dbo.fnPOItemStatus(POHdr.Status, POItemHdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), POItemHdr.HotStatus, " & _
                " " & _
                " POHdr.ReciptDate, POHdr.BuyerPODt, POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt) As ShipTargetDt, " & _
                " POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) As LatestDelDt, " & _
                " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) As ETD, " & _
                " " & _
                " ISNULL(POItemHdr.ItemID,'') As SetItemID, POItemHdr.ItemSet, ISNULL(HdrItm.ItemNo,'') As SetNo, " & _
                " ISNULL(POItemHdr.pRowID,'') as POHdrRowID, ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, " & _
                " ISNULL(POItemHdr.CustomerItemRef2,'') As CustomerItemRef2, " & _
                " ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef, " & _
                " ISNULL(POItemDtl.pRowID,'') as PODtlRowID, ISNULL(POItemDtl.ItemID,'') as ItemID, POItemDtl.OrderQty, ISNULL(DtlItm.ItemNo,'') As ItemNo, " & _
                " ISNULL(DtlItm.ItemBriefDescr,ISNULL(DtlItm.ItemDescr,'')) As ItemBriefDescr, " & _
                "  " & _
                " ISNULL(Cust.DisplayName,'') as Customer, POHdr.CustomerID, " & _
                " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(POHdr.VendorID,'') As VendorID, " & _
                " ISNULL(shMR.UserName,'') as MR, POHdr.MRTeam, " & _
                " ISNULL(POItemHdr.ColorID,'') As HdrColorID, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(POItemDtl.ColorID,'') As DtlColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl " & _
                " " & _
                " From POItemHdr " & _
                " Inner Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID" & _
                " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID " & _
                " Left Join ItemMst HdrItm On HdrItm.pRowID = POItemHdr.ItemID " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Left Join SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join GenMst On GenMst.pGenRowID = POItemHdr.ColorID And GenMst.GenID = '010' " & _
                " Left Join GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " " & _
                " Where 1=1 "
            ' ===== Exclude if already added ====================================
            strQry &= " And Not Exists (Select 1 From GroupTestingItemHdr gtIH Where gtIH.POItemDtlID = POItemDtl.pRowID) "

            ' ===== Must contains GTF Activity ==================================
            strQry &= " /*And Exists(Select 1 As GTFActivity From POTnA " & _
                "           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.numVal10 > 0 " & _
                "           Where POTnA.POItemDtlRowID = POItemDtl.pRowID)*/ "

            ' ===== Exclude if Any of GTF Activity Done =========================
            strQry &= " And Not Exists(Select 1 As GTFActivity From POTnA " & _
                "           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.numVal10 > 0 " & _
                "           Where POTnA.POITemdtlRowID = POItemDtl.pRowID And ActualDt is not null)"

            ' ===== Must contain Test Report Activity ===========================
            strQry &= " And Exists(Select 1 As TestReportCount From POTnA " & _
                "           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.numVal3 = 1 " & _
                "           Where POTnA.POITemdtlRowID = POItemDtl.pRowID And ActualDt is null And POTnA.recEnable = 1) "

            ' ===== Exclude if Test Report Valid ================================
            strQry &= " And Not Exists(Select Max(ValidUpto) From POTnATesting TR1 " & _
                "           Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA1.ActivityID And gdActivity.numVal3 = 1 And ISNULL(gdActivity.pGenRowID,'') = ISNULL(gdActivity.chrVal3,'')" & _
                "           Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "           Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "           Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "           Where PO1.CustomerID = POHdr.CustomerID " & _
                "           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                "               And TR1.TestStatus <> 1 " & _
                "               And Dtl1.ItemID = POItemDtl.ItemID " & _
                "               And POTnA1.recEnable = 1" & _
                "           Having Max(ValidUpto) >= ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.DeliveryDt,ISNULL(POItemHdr.ConfirmDelDt,POItemDtl.EndDt)))) "

            strQry &= " AND Convert(int,POHdr.Status) in (0,20,70) And POItemHdr.Status <= 20 "

            If Not String.IsNullOrEmpty(Request("CustomerID")) Then strQry &= " And POHdr.CustomerID = '" & Trim(Request("CustomerID")) & "' "
            If Not String.IsNullOrEmpty(Request("VendorID")) Then strQry &= " And POHdr.VendorID = '" & Trim(Request("VendorID")) & "' "

            ' --------------------------------------------------------

            Return strQry
        End Function

        Protected Sub FillGrid()
            Dim iLoop0, i, iPOType, iCheckbox As Integer
            Dim strLastPOID, strLastActivity, strLastPOItemDtl, strPOItemDtl, strToolTip, strItemRef, strLastItemID, strLastCustomeID, strLastVendorID, _
                strSaveHdrParam, strSaveItemParam, strSaveMaterialParam, strBPOAnchor, strPOIAnchor, strValue, strValue2, strVal, strVal2 As String
            Dim blnShowPO, blnShowPOItem As Boolean
            Dim dr() As DataRow

            strLastPOID = "" : strLastActivity = "" : strLastPOItemDtl = "" : strToolTip = "" : strLastCustomeID = ""
            strSaveHdrParam = "" : strSaveItemParam = "" : strSaveMaterialParam = "" : strLastItemID = "" : strLastVendorID = ""

            If IsNothing(dtPODtl) Then Exit Sub

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td colspan='" & IIf(Trim(strGroupHdrID) <> "", 4, 3) & "' valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>Item No</td>")
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>Item Ref</td>")

            If Trim(strGroupHdrID) = "" Then
                Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>Vendor</td>")
                Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>Customer</td>")
                Response.Write("<td nowrap valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>Merchandise</br>Resource</td>")
            End If

            Response.Write("<td colspan='" & IIf(Trim(strGroupHdrID) <> "", 3, 2) & "' valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>PO No.</td>")

            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>Order Quantity</td>")
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>PO Date</td>")
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>Ex-Factory</td>")
            Response.Write("</tr>")

            iCheckbox = 0
            For iLoop0 = (intSelectedPage * intPageSize) To dtPODtl.Rows.Count - 1
                If (iLoop0 >= ((intSelectedPage + 1) * intPageSize)) AndAlso (Trim(dtPODtl.Rows(iLoop0).Item("ItemID")) <> Trim(strLastItemID)) Then Exit For

                iPOType = Val(dtPODtl.Rows(iLoop0).Item("POType"))

                strSaveHdrParam = "" : strSaveItemParam = "" : strSaveMaterialParam = "" : blnShowPOItem = True

                blnShowPO = Trim(strLastPOID) <> Trim(dtPODtl.Rows(iLoop0).Item("POID"))
                blnShowPO = True
                blnShowPOItem = Trim(strLastItemID) <> Trim(dtPODtl.Rows(iLoop0).Item("ItemID")) OrElse Trim(strLastCustomeID) <> Trim(dtPODtl.Rows(iLoop0).Item("CustomerID")) OrElse Trim(strLastVendorID) <> Trim(dtPODtl.Rows(iLoop0).Item("VendorID"))

                If Trim(strGroupHdrID) = "" AndAlso blnShowPOItem Then
                    dr = dtPODtl.Select("ItemID = '" & Trim(dtPODtl.Rows(iLoop0).Item("ItemID")) & "' And CustomerID = '" & Trim(dtPODtl.Rows(iLoop0).Item("CustomerID")) & "' And VendorID = '" & Trim(dtPODtl.Rows(iLoop0).Item("VendorID")) & "'And POItemStatus = 0 ")
                    strVal = "" : strVal2 = "" : i = 0
                    While i < dr.Length
                        strPOItemDtl = Trim(dr(i).Item("PODtlRowID"))
                        strVal &= IIf(Trim(strVal) = "", "", "|") & strPOItemDtl
                        i += 1
                    End While

                    strSaveHdrParam = "<a class='AncHomePage' href='javascript:OnPOItemAnchorClick(" _
                        & Chr(34) & dtPODtl.Rows(iLoop0).Item("VendorID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("CustomerID") _
                        & "!~|" & strVal & Chr(34) & ")'>"
                End If

                If Trim(strGroupHdrID) = "" AndAlso blnShowPO Then
                    strVal = dtPODtl.Rows(iLoop0).Item("PODtlRowID")
                    strSaveItemParam = "<a class='AncHomePage' href='javascript:OnPOItemAnchorClick(" _
                        & Chr(34) & dtPODtl.Rows(iLoop0).Item("VendorID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("CustomerID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("PODtlRowID") _
                        & Chr(34) & ")'>"
                End If

                ' ---- Build Item Ref -------------------------------------------
                strItemRef = ""
                If iPOType < 50 Then
                    strItemRef &= Trim(dtPODtl.Rows(iLoop0).Item("CustomerItemRef"))
                Else : strItemRef &= Trim(dtPODtl.Rows(iLoop0).Item("VendorItemRef"))
                End If
                If Trim(strItemRef) <> "" Then
                    If Trim(dtPODtl.Rows(iLoop0).Item("SetItemID")) <> "" Then
                        strItemRef &= " (" & FrontObject.removeZeros(dtPODtl.Rows(iLoop0).Item("SetNo"), 2) & ") "
                    Else : strItemRef &= " (" & dtPODtl.Rows(iLoop0).Item("ItemSet") & ") "
                    End If
                End If
                If Trim(strItemRef) = "" Then
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItemRef = Trim(dtPODtl.Rows(iLoop0).Item("ItemNo"))
                    Else
                        strItemRef = FrontObject.removeZeros(Trim(dtPODtl.Rows(iLoop0).Item("ItemNo")), 2)
                    End If
                End If

                If Trim(dtPODtl.Rows(iLoop0).Item("ColorDescrDtl")) <> "" Then strItemRef &= " (" & Replace(Trim(dtPODtl.Rows(iLoop0).Item("ColorDescrDtl")), "'", "&#039;") & ")"
                ' ---------------------------------------------------------------

                Response.Write("<tr>")
                strValue = ""

                strBPOAnchor = "javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop0).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(iPOType > 50, "302015000", "301015000") & Chr(34) & ")"
                strPOIAnchor = "javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop0).Item("POID") & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop0).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(iPOType > 50, "302015000", "301015000") & Chr(34) & ")"

                ' Hot Status
                Response.Write("<td class='BorderBottom' align='left' valign='top'>")
                If blnShowPOItem Then
                    Response.Write("<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~19") & "' src='" & POFxn.GetPOItemVisibilityIcon(Val(dtPODtl.Rows(iLoop0).Item("HotStatus"))) & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Item Status Icon
                Response.Write("<td class='BorderBottom' align='left' valign='top'>")
                If blnShowPOItem Then
                    strValue = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop0).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                    strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop0).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, DictionaryCaption.LanguageType.BaseAndSecondLanguage)
                    Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                    Response.Write("</a>")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Check Box for Customer Item No. 
                If Trim(strGroupHdrID) <> "" Then
                    Response.Write("<td align='left' valign='top' class='BorderBottom'>")
                    If blnShowPOItem Then
                        strVal = IIf(dtPODtl.Rows(iLoop0).Item("POStatus") <> IIf(IsPOApprovalEnabled, 70, 0) Or Val(dtPODtl.Rows(iLoop0).Item("POItemStatus")) <> 0, "hidden", "none")
                        Response.Write("<input type='checkbox' name='chkPOItem_" & iCheckbox & "' id='chkPOItem_" & iCheckbox & "' style='visibility: " & strVal & "' onclick='javascript:OnPOChecked(" & (iCheckbox) & ")'  />")
                        Response.Write("</a>")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                End If

                ' Item Descr
                Response.Write("<td class='BorderRight BorderBottom' align='left' valign='top'>")
                If blnShowPOItem Then
                    If Trim(strGroupHdrID) = "" AndAlso dtPODtl.Rows(iLoop0).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) AndAlso Val(dtPODtl.Rows(iLoop0).Item("POItemStatus")) = 0 Then
                        Response.Write(strSaveHdrParam)
                    Else : Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                    End If
                    Response.Write(Replace(Trim(dtPODtl.Rows(iLoop0).Item("ItemNo")), "'", "&#39;") & "</a>")
                    'Response.Write(Replace(Trim(dtPODtl.Rows(iLoop0).Item("ItemBriefDescr")), "'", "&#39;") & "</a>")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Customer Item Ref Or Set No And Color
                Response.Write("<td class='BorderRight BorderBottom questext2' align='left' valign='top'>")
                Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                Response.Write(strItemRef & "</a>")
                Response.Write("</td>")


                If Trim(strGroupHdrID) = "" Then
                    ' Vendor
                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If blnShowPO Then
                        Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        Response.Write(Trim(dtPODtl.Rows(iLoop0).Item("Vendor")))
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    ' Customer
                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If blnShowPO Then
                        Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        Response.Write(Trim(dtPODtl.Rows(iLoop0).Item("Customer")))
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    ' MR
                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If blnShowPO Then
                        Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        Response.Write(Trim(dtPODtl.Rows(iLoop0).Item("MR")))
                    End If
                    Response.Write("</a>&nbsp;</td>")
                End If


                ' PO Status Icon
                Response.Write("<td align='left' valign='top' class='BorderBottom'>")
                If blnShowPO Then
                    strValue = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop0).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                    strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop0).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage)
                    Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Check Box for PO No. 
                If Trim(strGroupHdrID) <> "" Then
                    Response.Write("<td align='left' valign='top'  class='BorderBottom'>")
                    Response.Write("<input type='checkbox' name='chkPO_" & iCheckbox & "' id='chkPO_" & iCheckbox & "' " _
                        & " value='" & dtPODtl.Rows(iLoop0).Item("POID") & "'  " _
                        & " style='visibility: " & IIf(dtPODtl.Rows(iLoop0).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) AndAlso blnShowPO, "none", "hidden") & "' />")
                    Response.Write("</td>")
                End If

                ' Buyer or Temporary PO No
                Response.Write("<td align='left' valign='top'  class='BorderRight BorderBottom'>")
                If blnShowPO Then
                    If Trim(strGroupHdrID) = "" And dtPODtl.Rows(iLoop0).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) Then
                        Response.Write(strSaveItemParam)
                    Else : Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                    End If
                    Response.Write(IIf(Trim(dtPODtl.Rows(iLoop0).Item("PONO")) = "", Trim(dtPODtl.Rows(iLoop0).Item("IIPONO")), Trim(dtPODtl.Rows(iLoop0).Item("PONO"))) & " " & IIf(Trim(strGroupHdrID) = "", "</a>", "") & "")
                End If
                Response.Write("<input type='hidden' name='hdPORowID_" & iCheckbox & "' id='hdPORowID_" & iCheckbox & "' value='" & dtPODtl.Rows(iLoop0).Item("ItemID") & "' />")
                Response.Write("<input type='hidden' name='hdPOItemRowID_" & iCheckbox & "' id='hdPOItemRowID_" & iCheckbox & "' value='" & dtPODtl.Rows(iLoop0).Item("PODtlRowID") & "' />")
                Response.Write("&nbsp;</td>")


                ' Order Qty
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign='top'>")
                If intInspectionMode > 3 Then Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop0).Item("ItemID") & Chr(34) & ")'>")
                Response.Write(Format(dtPODtl.Rows(iLoop0).Item("OrderQty"), "##,##0") & "&nbsp;")
                Response.Write("</a>")
                Response.Write("</td>")

                ' PO Date
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom '>")
                Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                If Not IsDBNull(dtPODtl.Rows(iLoop0).Item("BuyerPODt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("BuyerPODt"), intDtFormat, True, False))
                ElseIf Not IsDBNull(dtPODtl.Rows(iLoop0).Item("ReciptDate")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("ReciptDate"), intDtFormat, True, False))
                Else : Response.Write("- N A -")
                End If
                Response.Write("</a>&nbsp;</td>")

                ' Ex-Factory
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom '>")
                Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                If Not IsDBNull(dtPODtl.Rows(iLoop0).Item("ExFactory")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("ExFactory"), intDtFormat, True, False))
                ElseIf Not IsDBNull(dtPODtl.Rows(iLoop0).Item("ConfirmDelDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("ConfirmDelDt"), intDtFormat, True, False))
                ElseIf Not IsDBNull(dtPODtl.Rows(iLoop0).Item("DeliveryDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("DeliveryDt"), intDtFormat, True, False))
                Else : Response.Write("- N A -")
                End If
                Response.Write("</a>&nbsp;</td>")

                Response.Write("</tr>")

                strLastItemID = Trim(dtPODtl.Rows(iLoop0).Item("ItemID"))
                strLastCustomeID = Trim(dtPODtl.Rows(iLoop0).Item("CustomerID"))
                strLastVendorID = Trim(dtPODtl.Rows(iLoop0).Item("VendorID"))
                strLastPOID = Trim(dtPODtl.Rows(iLoop0).Item("POID"))
                strLastPOItemDtl = Trim(dtPODtl.Rows(iLoop0).Item("PODtlRowID"))
                iCheckbox += 1
            Next
            iLoop0 = IIf(intInspectionMode > 3, IIf(strGroupHdrID <> "", 2, 1), 0)
            iLoop0 += IIf(strGroupHdrID <> "", 17, 20)
            Response.Write("<tr><td colspan='" & iLoop0 & "' class='silver BorderPageBottom'>")
            Response.Write(" <input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub

#End Region

#Region " Save Information "
        Protected Sub btnSaveData_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSaveData.ServerClick
            If Trim(hdSaveValue.Value) = "" Then Exit Sub
            Dim strGroupID, strPOItemIDs As String

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' Header
            If Trim(strGroupHdrID) = "" Then
                If Not AddGroupTestingHdr(hdSaveValue.Value) Then
                    ErrorCode2Msg("Could not insert Group Testing Header")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If

            ' Set GroupID, either Old or new generated
            strGroupID = IIf(Not String.IsNullOrEmpty(strGroupHdrID), strGroupHdrID, strNewGroupHdrID)

            ' Items
            If Trim(strGroupHdrID) <> "" Then
                strPOItemIDs = hdSaveValue.Value
            Else : strPOItemIDs = Split(hdSaveValue.Value, "!~|")(2)
            End If

            If Not AddGroupTestingItemDtl(strGroupID, strPOItemIDs) Then
                ErrorCode2Msg("Could not insert PO Items")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            ' Activity
            If Trim(strGroupHdrID) = "" OrElse Val(Request("ActivityCount")) < 1 Then
                If Not AddGroupTestingActivityDetails(strGroupID) Then
                    ErrorCode2Msg("Could not insert Group Testing Activity Details")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If

            CommonFxn.ExecuteQuery("Commit Tran")

            If Trim(strGroupHdrID) = "" Then
                Response.Redirect("GroupTesting.aspx?OptionID=301019000&pRowID=" & Trim(strNewGroupHdrID) & "")
            Else : blnRefresh = True
            End If
        End Sub

        Private Function AddGroupTestingHdr(ByVal strAddQRParam As String) As Boolean
            Dim sQry, arrTemp() As String

            arrTemp = Split(strAddQRParam, "!~|")
            If arrTemp.Length < 4 Then ReDim Preserve arrTemp(3)

            strNewGroupHdrID = CommonFxn.GenerateNewID("GroupTestingHdr")
            sQry = " Insert into GroupTestingHdr (pRowID, LocID, VendorID, CustomerID, recUser) " & _
                " Values ( '" & strNewGroupHdrID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " " & IIf(Trim(arrTemp(0)) = "", "Null", "'" & Trim(arrTemp(0)) & "'") & ", " & _
                " '" & Trim(arrTemp(1)) & "', " & _
                " '" & CommonFxn.User.ID & "' ) "

            Return Not CommonFxn.ExecuteQuery(sQry, strNewGroupHdrID, "Insertion", "GroupTestingHdr") < 0
        End Function

        Private Function AddGroupTestingItemDtl(ByVal strGroupID As String, ByVal strPOItemIDs As String) As Boolean
            Dim sQry, strNewID, arrPOItemIds() As String

            If Trim(strPOItemIDs) = "" Then Return True
            arrPOItemIds = strPOItemIDs.Split("|")

            For intLoop = 0 To arrPOItemIds.Length - 1
                If Trim(arrPOItemIds(intLoop)) = "" Then Continue For

                strNewID = CommonFxn.GenerateNewID("GroupTestingItemHdr")
                sQry = "IF NOT EXISTS(Select * From GroupTestingItemHdr Where POItemDtlID = '" & Trim(arrPOItemIds(intLoop)) & "') Begin " & _
                    " Insert into GroupTestingItemHdr (pRowID, LocID, GroupID, POItemDtlID, recUser, recAddUser) " & _
                    " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strGroupID & "'," & _
                    " '" & Trim(arrPOItemIds(intLoop)) & "', " & _
                    " '" & CommonFxn.User.ID & "'," & _
                    " '" & CommonFxn.User.ID & "' ) End"

                If CommonFxn.ExecuteQuery(sQry, strNewID, "Insertion", "GroupTestingItemHdr") < 0 Then Return False
            Next
            Return True
        End Function

        Private Function AddGroupTestingActivityDetails(ByVal strGroupID As String) As Boolean
            Dim sQry, strNewID As String

            ' ---- Load Activity Details where corresponding activity is Test Report ----------
            sQry = "Select POTnA.ActivityID, POTnA.sysEstimated, POTnA.EstimatedDt, POTnA.StartsysEstimated, POTnA.StartEstimatedDt " & _
                " From POTnA " & _
                " Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.chrVal3 <> '' And gdActivity.recEnable = 1 " & _
                " Inner JOin GenMst gdCrActivity On gdCrActivity.pGenRowID = gdActivity.chrVal3 And gdCrActivity.numVal3 = 1  " & _
                " Where POTnA.POItemDtlRowID in (Select Top 1 itm.POItemDtlID From GroupTestingItemHdr itm Where itm.GroupID = '" & Trim(strGroupID) & "' Order by itm.pRowID) " & _
                " And POTnA.ActualDt Is Null And POTnA.recEnable = 1 "

            sQry &= " UNION "

            ' Load Test Report
            sQry &= " Select POTnA.ActivityID, POTnA.sysEstimated, POTnA.EstimatedDt, POTnA.StartsysEstimated, POTnA.StartEstimatedDt " & _
            " From POTnA " & _
            " Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And gdActivity.numVal3 = 1 And gdActivity.recEnable = 1 " & _
            " Where POTnA.POItemDtlRowID in (Select Top 1 itm.POItemDtlID From GroupTestingItemHdr itm Where itm.GroupID = '" & Trim(strGroupID) & "' Order by itm.pRowID) " & _
            " And POTnA.ActualDt Is Null And POTnA.recEnable = 1"
            DataSet = CommonFxn.GetData(sQry)

            If DataSet Is Nothing OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return False
            ' -------------------------------------------------------------------

            ' -- Save Group Testing Activity Log --------------------------------
            For intLoop = 0 To DataSet.Tables(0).Rows.Count - 1

                strNewID = CommonFxn.GenerateNewID("GroupTestingLog")
                sQry = " Insert into GroupTestingLog (pRowID, LocID, GroupID, ActivityID, EstimatedDt, StartEstimatedDt, recUser, recAddUser) " & _
                    " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strGroupID & "'," & _
                    " '" & Trim(DataSet.Tables(0).Rows(intLoop).Item("ActivityID")) & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(intLoop).Item("EstimatedDt"))) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(intLoop).Item("StartEstimatedDt"))) & ", " & _
                    " '" & CommonFxn.User.ID & "'," & _
                    " '" & CommonFxn.User.ID & "' ) "

                If CommonFxn.ExecuteQuery(sQry, strNewID, "Insertion", "GroupTestingLog") < 0 Then Return False
            Next
            ' -------------------------------------------------------------------
            Return True
        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            Dim strValue, strValue1 As String

            ' ----- Register AJAX --------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POItemListHelp,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('POITEMLISTHELP', POItemListHelp, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            If Trim(strGroupHdrID) = "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & " SetAttributeByID('" & btnSaveData.ClientID & "', '', 'display', 'none');" & Chr(34) & ",500); " & vbNewLine)
            End If
            ' ----------------------------------------------------------------------

            ' ---- Save Selected checkbox Values -----------------------------------
            sbScript.Append(" function SaveCheckBoxValue() { " & vbNewLine)
            sbScript.Append("   var i, iLen, sSave = '', sVal, sMat;" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount',''));" & vbNewLine)

            sbScript.Append("  for(i = 0; i < iLen; i++){ " & vbNewLine)
            sbScript.Append("       if(GetObjectByID('chkPO_' + i) == null || GetAttributeByID('chkPO_' + i, '', 'visibility') == 'hidden') continue;" & vbNewLine)
            sbScript.Append("    sVal = GetValueByID('hdPOItemRowID_' + i, ''); " & vbNewLine)
            sbScript.Append("    if(IsBlank(sVal)) continue; " & vbNewLine)
            sbScript.Append("    if(!GetValueByID('chkPO_' + i, 'chk')) continue; " & vbNewLine)
            sbScript.Append("    sSave +=((!IsBlank(sSave)) ? '|':'') + sVal;" & vbNewLine)
            sbScript.Append("   } //for " & vbNewLine)
            sbScript.Append("  SetValueByID('" & hdSaveValue.ClientID & "', '', sSave);" & vbNewLine)
            sbScript.Append("  return true;" & vbNewLine)
            sbScript.Append("} " & vbNewLine)

            ' ----------------------------------------------------------------------

            ' ---- EDIT QR - PO Checkbox Functionality -----------------------------
            sbScript.Append("function OnPOChecked(jIdx) { " & vbNewLine)
            sbScript.Append("   var i, iLen, sPOID, sActID, IsPOChecked, objSelItem;" & vbNewLine)
            sbScript.Append("   sPOID = GetValueByID('hdPORowID_' + jIdx, '');" & vbNewLine)

            sbScript.Append("   IsPOChecked = GetValueByID('chkPOItem_' + jIdx, 'chk');" & vbNewLine)
            sbScript.Append("   if(IsBlank(sPOID)) return;" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount',''));" & vbNewLine)

            sbScript.Append("  for(i = jIdx; i < iLen; i++){ " & vbNewLine)
            sbScript.Append("       if(GetValueByID('hdPORowID_'+ i,'') != sPOID) break; " & vbNewLine)
            sbScript.Append("       objSelItem = GetObjectByID('chkPO_' + i);" & vbNewLine)
            sbScript.Append("       if(objSelItem == null || objSelItem.style.visibility == 'hidden') continue; " & vbNewLine)
            sbScript.Append("       objSelItem.checked = IsPOChecked; " & vbNewLine)
            'sbScript.Append("       OnPOItemChecked(i); " & vbNewLine)
            sbScript.Append("   } //for " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- EDIT QR - Item Checkbox Functionality ---------------------------
            'sbScript.Append("function OnPOItemChecked(jIdx) { " & vbNewLine)
            'sbScript.Append("   var chkPOItem, IsPOItemChecked, objMatItem; " & vbNewLine)
            'sbScript.Append("   chkPOItem = GetObjectByID('chkPOItem_' + jIdx);" & vbNewLine)
            'sbScript.Append("   if(chkPOItem == null || chkPOItem.style.visibility == 'hidden') return; " & vbNewLine)
            'sbScript.Append("   sPOItemRowID = GetValueByID('hdPOItemRowID_' + jIdx, ''); " & vbNewLine)
            'sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount',''));" & vbNewLine)

            'sbScript.Append("   for(i = jIdx; i < iLen; i++){ " & vbNewLine)
            'sbScript.Append("       if(GetValueByID('hdPOItemRowID_'+ i,'') != sPOItemRowID) break; " & vbNewLine)
            'sbScript.Append("       objMatItem = GetObjectByID('chkMaterial_' + i);" & vbNewLine)
            'sbScript.Append("       if(objMatItem == null || objMatItem.style.visibility == 'hidden') continue;" & vbNewLine)
            'sbScript.Append("       objMatItem.checked = chkPOItem.checked; " & vbNewLine)
            'sbScript.Append("     } " & vbNewLine)
            'sbScript.Append("} " & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- ADD QR - PO / Item - Anchor -------------------------------------
            sbScript.Append("function OnPOItemAnchorClick(sParam) {" & vbNewLine)
            sbScript.Append("  if(!IsBlank(GetValueByID('" & hdSaveValue.ClientID & "'))){alert('Please wait.. request already submitted for processing.'); return;}" & vbNewLine)
            sbScript.Append("  SetValueByID('" & hdSaveValue.ClientID & "', '', sParam); " & vbNewLine)
            sbScript.Append("  SetAttributeByID('" & btnSaveData.ClientID & "', '', 'click', ''); " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function jsContentPageLoad() { " & vbNewLine)
            If blnRefresh Then
                strValue = Trim(strGroupHdrID) : If Trim(strValue) = "" Then strValue = Trim(strNewGroupHdrID)
                If Trim(strValue) <> "" Then
                    sbScript.Append(" SetParentAttributeByID('btnRefreshFromChild','','click',''); " & vbNewLine)
                    sbScript.Append(" window.close(); " & vbNewLine)
                End If

            End If
            sbScript.Append(" SetValueByID('" & hdSaveValue.ClientID & "', '', ''); " & vbNewLine)

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(760, 550, true);" & vbNewLine)
            End If
            sbScript.Append("} ")
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
