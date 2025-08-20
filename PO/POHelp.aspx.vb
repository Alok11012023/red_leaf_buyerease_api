Namespace BuyerEaseBH

    Partial Class POHelp
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DataSet As New DataSet
        Public DtHdr, dtPOHdr As DataTable

        Public strOptionID, strInvoiceID, strParamText, strParamString, arrParamString(), strCaptionConfigPrefix, strValue As String
        Public intPageSize, intDtFormat, intShipperMode, intSelectedPage, intTotalPages As Integer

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
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strInvoiceID = Trim(Request("HdrID"))
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' -- Advance Search String -------------------------------------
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
            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------
            If Not FillDetail() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            strCaptionConfigPrefix = "76~21~"
            Me.Title = "PO Item Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region



#Region " Load & Display PO Data "
        Private Function FillDetail() As Boolean
            Dim strQry, strView, strValue, strValue1 As String

           

            strQry = "Select Distinct ItemHDr.POID " & _
                     " From PoItemHdr ItemHDr " & _
                     " Inner Join POHdr pHdr on pHdr.pRowID=ItemHdr.POID " & _
                     " left Join AssoHeader Cust on Cust.pRowID=pHdr.CustomerID " & _
                     " left Join AssoHeader Ven on Ven.pRowID=pHdr.VendorID " & _
                     " Left Join GenMst gdShip on gdShip.GenID = '175' And gdShip.pGenRowID = ItemHdr.ShipModeID " & _
                     " where 1=1 and pHdr.Status<>50  "

            '=== Quick Search ==============================

            If Trim(txtSearch.Value) <> "" Then
                strQry &= " And ( pHdr.BuyerPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or pHdr.IIPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or pHdr.pRowID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or pHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 3), "'", "''") & "%' " & _
                    " Or Cust.DisplayName like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or Ven.DisplayName like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ItemHdr.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                    " Or ItemHdr.CustomerItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or ItemHdr.CustomerItemRef2 like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or ItemHdr.VendorItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ItemHdr.UPCNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " ) "
            End If
            ' ------------------------------------------------------------------

            '' == Advance Search ============================================================================
            '' -- Period ----------------------------------------------
            Select Val(arrParamString(24))
                Case 1, 2, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate"))
                    strQry &= " And pHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                       " And DateAdd(d, -1, pHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 11, 12, 13, 14, 15, 18
                    If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(ItemHdr.ShipTargetDt,Hdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        strValue = "ISNULL(ItemHdr.ExtendedDt,Hdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "ItemHdr.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "ItemHdr.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "ItemHdr.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "ItemHdr.DeliveryDt"
                    End If
                    strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case Else       ' ALL
                    '       ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strQry &= " and ItemHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            '' -- End - Order Type ------------------------------------

            '' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(26))
                Case 0                  ' 0 - Open
                    strQry &= " And ( Convert(int,pHdr.Status) in (0,20) And ISNULL(ItemHdr.Status,0) in (0,20) ) "

                Case 20                 ' 20 - On Hold
                    strQry &= " And ( (Convert(int,pHdr.Status) = 20 And ISNULL(ItemHdr.Status,0) in (0,20) ) Or (Convert(int,pHdr.Status) in (0,20) And ISNULL(ItemHdr.Status,0) = 20) ) "


                Case 65                  ' 65 - Closed
                    strQry &= " And ( (Convert(int,pHdr.Status) = 65 And ISNULL(ItemHdr.Status,0) <> 50) Or ISNULL(ItemHdr.Status,0) = 65) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(27)) <> "" Then
                strQry &= " And ItemHdr.POLevelID = '" & Trim(arrParamString(27)) & "' "
            End If
            ' -- End - PO Level --------------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                    Select Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strQry &= " And (ItemHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            "   ) "

                    Case 12             ' 12 - Customer
                        strQry &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                           " ) "

                    Case 13             ' 13 - Vendor
                        strQry &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                    Case 21             ' 21 - Item
                        strQry &= " And ( ItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case Else           ' ALL
                        strQry &= " And (pHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or pHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or pHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or pHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or ItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                End Select
                        End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            strQry &= FrontObject.GetMultiSelectionHelp("pHdr.CustomerID", Trim(arrParamString(81)))
            'Vendor
            strQry &= FrontObject.GetMultiSelectionHelp(" pHdr.VendorID", Trim(arrParamString(82)))
            'Buyer
            strQry &= FrontObject.GetMultiSelectionHelp("pHdr.BuyerID", Trim(arrParamString(84)))
            ' Product Category
            strQry &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(85)), " ItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where POItemDtl.POItemHdrID = ItemHdr.pRowID  ##WHERE## )")

            ' Product
            strQry &= FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(86)), "ItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where POItemDtl.POItemHdrID = ItemHdr.pRowID ##WHERE## )")

            ' Ship Via
            strQry &= FrontObject.GetMultiSelectionHelp("ItemHdr.ShipModeID", Trim(arrParamString(87)))
            'POL
            strQry &= FrontObject.GetMultiSelectionHelp("ItemHdr.PortOfLoadingID", Trim(arrParamString(88)))
            'POD
            strQry &= FrontObject.GetMultiSelectionHelp("ItemHdr.PortOfDischargeID", Trim(arrParamString(89)))
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================
            strQry &= " Order By ItemHDr.POID "
            ' --------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            DtHdr = DataSet.Tables(0)
            If IsNothing(DtHdr) Then Return False
            'FillGrid()
            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
            Return True
        End Function
        Public Sub FillGrid()
            Dim intLoop, intI, intPOTypeID As Integer
            Dim strParam, strOneSet, strLastPOID, strPORef, strItemRef, strItemBody, strTooltip, strValue, StrPoDtlQry As String
            Dim blnCoordination, blnSales, blnPurchase As Boolean

            Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<TR>")
            Response.Write("<TD colspan='2' valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Select<br />PO<br />No.</TD>")
            Response.Write("<TD colspan='2' valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Customer<br />Reference</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Order<br />Quantity</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>PO<br />Date</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Customer</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Vendor</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Ship<BR>Via</TD>")
            Response.Write("</TR>")
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To DtHdr.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                StrPoDtlQry = "Select ItemHDr.POID,Isnull(pHdr.BuyerPONo,'') as PONO,Isnull(pHdr.IIPONo,'') as IIPONo,pHdr.Status as POStatus, ItemHdr.pRowID ItemHdrID," & _
                         "  CusRefNO=(Case when Isnull(ItemHDr.CustomerItemDescr,'')<>'' then ItemHDr.CustomerItemDescr else  Isnull(ItemHDr.ItemNo,'')  End ), " & _
                         " ItemHDr.Qty, Isnull(pHdr.BuyerPoDT,ReciptDate) as PoDt ,Isnull(pHdr.CustomerID,'') as CustomerID,Cust.DisplayName as Customer, " & _
                         " Isnull(pHdr.VendorID,'') as VendorID,Isnull(Ven.DisplayName,'') as Vendor,ItemHdr.ExFactory, " & _
                         " ISnull(gdShip.MainDescr,'') as ShipVia,ItemHdr.Status as ItemStatus,Isnull(ItemHDr.ItemNo,'') as ItemNo " & _
                         " From PoItemHdr ItemHDr " & _
                         " Inner Join POHdr pHdr on pHdr.pRowID=ItemHdr.POID " & _
                         " left Join AssoHeader Cust on Cust.pRowID=pHdr.CustomerID " & _
                         " left Join AssoHeader Ven on Ven.pRowID=pHdr.VendorID " & _
                         " Left Join GenMst gdShip on gdShip.GenID = '175' And gdShip.pGenRowID = ItemHdr.ShipModeID " & _
                         " where 1=1 and ItemHDr.POID='" & Trim(DtHdr.Rows(j).Item("POID")) & "'  "

                '' == Advance Search ============================================================================
                '' -- Period ----------------------------------------------
                Select Case Val(arrParamString(24))
                    Case 1, 2, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 99 - Date of Creation
                        strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate"))
                        StrPoDtlQry &= " And pHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                           " And DateAdd(d, -1, pHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                    Case 11, 12, 13, 14, 15, 18
                        If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                            strValue = "ISNULL(ItemHdr.ShipTargetDt,Hdr.ConfirmDelDt)"
                        ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                            strValue = "ISNULL(ItemHdr.ExtendedDt,Hdr.ConfirmDelDt)"
                        ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                            strValue = "ItemHdr.ExtendedDt"
                        ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                            strValue = "ItemHdr.ExFactory"
                        ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                            strValue = "ItemHdr.ConfirmDelDt"
                        Else                                        ' 11 - Delivery Date
                            strValue = "ItemHdr.DeliveryDt"
                        End If
                        StrPoDtlQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                    Case Else       ' ALL
                        '       ' DO Nothing
                End Select
                ' -- End - Period ----------------------------------------

                ' -- Order Type ------------------------------------------
                If Val(arrParamString(25)) > 0 Then StrPoDtlQry &= " and ItemHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
                '' -- End - Order Type ------------------------------------

                '' -- Order Status ----------------------------------------
                Select Case Val(arrParamString(26))
                    Case 0                  ' 0 - Open
                        StrPoDtlQry &= " And ( Convert(int,pHdr.Status) in (0,20) And ISNULL(ItemHdr.Status,0) in (0,20) ) "

                    Case 20                 ' 20 - On Hold
                        StrPoDtlQry &= " And ( (Convert(int,pHdr.Status) = 20 And ISNULL(ItemHdr.Status,0) in (0,20) ) Or (Convert(int,pHdr.Status) in (0,20) And ISNULL(ItemHdr.Status,0) = 20) ) "


                    Case 65                  ' 65 - Closed
                        StrPoDtlQry &= " And ( (Convert(int,pHdr.Status) = 65 And ISNULL(ItemHdr.Status,0) <> 50) Or ISNULL(ItemHdr.Status,0) = 65) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Order Status ----------------------------------

                ' -- PO Level --------------------------------------------
                If Trim(arrParamString(27)) <> "" Then
                    StrPoDtlQry &= " And ItemHdr.POLevelID = '" & Trim(arrParamString(27)) & "' "
                End If
                ' -- End - PO Level --------------------------------------

                ' -- Search ----------------------------------------------
                If Trim(arrParamString(46)) <> "" Then
                    strValue = Trim(arrParamString(46))
                    Select Case Val(arrParamString(30))
                        Case 11             ' 11 - PO
                            StrPoDtlQry &= " And (ItemHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                                "   ) "

                        Case 12             ' 12 - Customer
                            StrPoDtlQry &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                               " ) "

                        Case 13             ' 13 - Vendor
                            StrPoDtlQry &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "   ) "
                        Case 21             ' 21 - Item
                            StrPoDtlQry &= " And ( ItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "   ) "

                        Case Else           ' ALL
                            StrPoDtlQry &= " And (pHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or pHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or pHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or pHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                                " Or ItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "   ) "
                    End Select
                End If
                ' -- End - Search ----------------------------------------

                ' -- Selection Criteria ----------------------------------
                ' Customer; Buyer; Department; Customer Country
                StrPoDtlQry &= FrontObject.GetMultiSelectionHelp("pHdr.CustomerID", Trim(arrParamString(81)))
                'Vendor
                StrPoDtlQry &= FrontObject.GetMultiSelectionHelp(" pHdr.VendorID", Trim(arrParamString(82)))
                'Buyer
                StrPoDtlQry &= FrontObject.GetMultiSelectionHelp("pHdr.BuyerID", Trim(arrParamString(84)))
                ' Product Category
                StrPoDtlQry &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(85)), " ItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                    " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                    " Where POItemDtl.POItemHdrID = ItemHdr.pRowID  ##WHERE## )")

                ' Product
                StrPoDtlQry &= FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(86)), "ItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    " Where POItemDtl.POItemHdrID = ItemHdr.pRowID ##WHERE## )")

                ' Ship Via
                StrPoDtlQry &= FrontObject.GetMultiSelectionHelp("ItemHdr.ShipModeID", Trim(arrParamString(87)))
                'POL
                StrPoDtlQry &= FrontObject.GetMultiSelectionHelp("ItemHdr.PortOfLoadingID", Trim(arrParamString(88)))
                'POD
                StrPoDtlQry &= FrontObject.GetMultiSelectionHelp("ItemHdr.PortOfDischargeID", Trim(arrParamString(89)))
                ' -- End - Selection Criteria ----------------------------
                ' == End - Advance Search ======================================================================
                StrPoDtlQry &= " Order By ItemHDr.POID "

                DataSet = CommonFxn.GetData(StrPoDtlQry)
                dtPOHdr = DataSet.Tables(0)

                strParam = "" : strLastPOID = ""

                For i = 0 To dtPOHdr.Rows.Count - 1
                    If dtPOHdr.Rows.Count < 1 Then Continue For

                    Response.Write("<tr>")

                    ' PO Status Icon

                    strValue = IIf(dtPOHdr.Rows(i).Item("POStatus") = "65", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue), _
                                       IIf(dtPOHdr.Rows(i).Item("POStatus") = "50", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue), _
                                           IIf(dtPOHdr.Rows(i).Item("POStatus") = "20", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HandIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue))))
                    Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderBottom'>")
                    If strLastPOID <> dtPOHdr.Rows(i).Item("POID") Then
                        Response.Write("<img src='" & strValue & "' />")
                    Else
                        Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                    ' ---==================== PO Dtl =================================================
                    ' ------ Build PO Ref -----------------------
                    strPORef = IIf(Trim(dtPOHdr.Rows(i).Item("PONO")) = "", Trim(dtPOHdr.Rows(i).Item("IIPONo")), Trim(dtPOHdr.Rows(i).Item("PONO")))
                    ' -------------------------------------------
                    ' Buyer or Temporary PO No
                    Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderRight BorderBottom'>")
                    If strLastPOID <> dtPOHdr.Rows(i).Item("POID") Then

                        Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "CFLPO" & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(i).Item("POID") & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(i).Item("POID") & Chr(34) & ")'>")

                        Response.Write(strPORef & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")
                    '===================== PO Item Dtl ===============================================

                    strValue = IIf(dtPOHdr.Rows(i).Item("ItemStatus") = "65", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue), _
                          IIf(dtPOHdr.Rows(i).Item("ItemStatus") = "50", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue), _
                              IIf(dtPOHdr.Rows(i).Item("ItemStatus") = "20", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HandIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue))))
                    ' Item Status Icon
                    Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderBottom'>")
                    Response.Write("<img src='" & strValue & "' />")
                    Response.Write("</td>")

                    ' Customer Item Ref Or Set No
                    ' ------ Build Item Ref ---------------------
                    strItemRef = ""
                    If Trim(dtPOHdr.Rows(i).Item("CusRefNO")) <> "" Then
                        strItemRef &= Trim(dtPOHdr.Rows(i).Item("CusRefNO"))
                    Else
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            strItemRef &= Trim(dtPOHdr.Rows(i).Item("ItemNo"))
                        Else
                            strItemRef &= FrontObject.removeZeros(dtPOHdr.Rows(i).Item("ItemNo"), 2)
                        End If
                    End If

                    strItemRef = Replace(strItemRef, "'", "&#039;")
                    ' -------------------------------------------

                    strOneSet = dtPOHdr.Rows(i).Item("POID")
                    Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align=left valign=top>")

                    Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "CFLPOITEM" & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(i).Item("ItemHdrID") & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(i).Item("ItemHdrID") & Chr(34) & ")'>")
                    Response.Write(strItemRef & "</a>&nbsp;</td>")

                    ' Order Qty
                    Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Format(dtPOHdr.Rows(i).Item("Qty"), "##,##0.####") & "&nbsp;</TD>")

                    ' PO Date
                    Response.Write("<td align='center' valign=top class='BorderRight BorderBottom questext2'>")
                    Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(i).Item("POID") & Chr(34) & ")'>")
                    If Not IsDBNull(dtPOHdr.Rows(i).Item("PoDt")) Then
                        Response.Write(CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(i).Item("PoDt"), intDtFormat, True))
                    Else
                        Response.Write("- N A -")
                    End If
                    Response.Write("</a>&nbsp;</td>")
                    ' Customer
                    Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align='left' valign=top>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(i).Item("CustomerID") & Chr(34) & ")' class='questions'>")
                    Response.Write(Trim(dtPOHdr.Rows(i).Item("Customer")))
                    Response.Write("&nbsp;</TD>")

                    ' Vendor
                    Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align='left' valign=top>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(i).Item("VendorID") & Chr(34) & ")' class='questions'>")
                    Response.Write(Trim(dtPOHdr.Rows(i).Item("Vendor")))
                    Response.Write("&nbsp;</TD>")

                    ' ExFactory Date
                    Response.Write("<td align='center' valign=top class='BorderRight BorderBottom questext2'>")
                    Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(i).Item("POID") & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(i).Item("POID") & Chr(34) & ")'>")
                    If Not IsDBNull(dtPOHdr.Rows(i).Item("ExFactory")) Then
                        Response.Write(CommonFxn.DateCheck.DateToString(dtPOHdr.Rows(i).Item("ExFactory"), intDtFormat, True))
                    Else
                        Response.Write("- N A -")
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    ' Ship Via
                    Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align='left' valign='top'>")
                    Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(i).Item("POID") & Chr(34) & ", " & Chr(34) & dtPOHdr.Rows(i).Item("POID") & Chr(34) & ")'>")
                    Response.Write(Replace(Trim(dtPOHdr.Rows(i).Item("ShipVia")), "'", "&#039;"))
                    Response.Write("</a>&nbsp;</TD>")

                    Response.Write("</TR>")

                    strLastPOID = dtPOHdr.Rows(i).Item("POID")
                Next
            Next
            Response.Write("<TR><TD colspan='10' class='silver BorderPageBottom'>&nbsp;</TD></TR>")

            Response.Write("</Table>")
        End Sub
        'Private Function FillDetailV1(Optional ByVal strProcRange As String = "") As DataTable
        '    Dim strQry, strValue, strValue1 As String

        '    ' ------- Inspected-T-D - Only for Coordination Order --------
        '    If CommonFxn.GetValidationValue(38) = 1 Then                ' Aginst Inspection done in PO TnA
        '        strValue = " (Case " & _
        '            "   When (Select Count(*) From POItemDtl pDtl " & _
        '            "           Inner Join POTnA pTnA on pTnA.POItemDtlRowID = pDtl.pRowID " & _
        '            "                   And pTnA.ActivityID = 'SYS0000003' And pTnA.ActualDt is not null " & _
        '            "           Where pDtl.POItemHdrID = Hdr.pRowID) > 0 " & _
        '            "   Then 0 Else Hdr.Qty End) "
        '    Else            ' If CommonFxn.GetValidationValue(38) = 0 Then                ' Aginst QR
        '        strValue = " ISNULL((Select MIN(ISNULL(tbl.AcceptedQty,0) / (Case When QRPO.QtySet <= 0 Then 1 Else QRPO.QtySet End)) As AcceptedSetQty " & _
        '            " 	    From POItemDtl QRPO " & _
        '            " 	    Left Join (Select QRP.POItemDtlRowID, Sum(QRP.AcceptedQty) As AcceptedQty From QRPOItemDtl QRP " & _
        '            " 		        Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID " & _
        '            "                           And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45', '50') " & _
        '            " 		        Group by QRP.POItemDtlRowID) tbl On tbl.POItemDtlRowID = QRPO.pRowID " & _
        '            " 	    Where QRPO.POItemHdrID = Hdr.pRowID),0) "
        '    End If
        '    ' ------------------------------------------------------------

        '    ' ------------Load PO Item details----------------------------
        '    strQry = " Select pRowId,Isnull(BuyerPONo,'') as PONO from POHdr PO where  Status<>50 "


        '    ' ------------------------------------------------------------------

        '    ' -- Filter for Customer, Vendor & LR - If Selected or Existing Invoice -----------------------
        '    If Trim(dtInvHdr.Rows(0).Item("LRID")) <> "" Then strQry &= " And PO.LRID = '" & Trim(dtInvHdr.Rows(0).Item("LRID")) & "' "
        '    If Trim(dtInvHdr.Rows(0).Item("CustomerID")) <> "" Then strQry &= " And PO.CustomerID = '" & Trim(dtInvHdr.Rows(0).Item("CustomerID")) & "' "
        '    If Trim(dtInvHdr.Rows(0).Item("CompanyID")) <> "" Then strQry &= " And PO.CompanyID = '" & Trim(dtInvHdr.Rows(0).Item("CompanyID")) & "' "
        '    If Trim(dtInvHdr.Rows(0).Item("VendorID")) <> "" Then
        '        strQry &= " And PO.VendorID = '" & Trim(dtInvHdr.Rows(0).Item("VendorID")) & "' "
        '        If Val(dtInvHdr.Rows(0).Item("POType")) < 20 Then
        '            strQry &= " And Convert(int,PO.POType) < 20 "
        '        Else
        '            strQry &= " And Convert(int,PO.POType) = " & Val(dtInvHdr.Rows(0).Item("POType")) & " "
        '        End If
        '    End If

        '    ' ------------------------------------------------------------------
        '    If Trim(strProcRange) <> "" Then strQry &= " And Hdr.pRowID in (" & strProcRange & ") "
        '    If Trim(txtSearch.Value) <> "" Then
        '        strQry &= " And ( PO.BuyerPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '            " Or PO.IIPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '            " Or PO.pRowID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '            " Or PO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 3), "'", "''") & "%' " & _
        '            " Or HdrItm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
        '            " Or Hdr.CustomerItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
        '            " Or Hdr.CustomerItemRef2 like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
        '            " Or Hdr.VendorItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '            " Or Hdr.UPCNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '            " Or GenColor.MainDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '            " ) "
        '    End If
        '    ' ------------------------------------------------------------------

        '    ' == Advance Search ============================================================================
        '    ' -- Period ----------------------------------------------
        '    Select Case Val(arrParamString(24))
        '        Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
        '            strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
        '            strQry &= " And PO." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
        '                " And DateAdd(d, -1, PO." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

        '        Case 11, 12, 13, 14, 15, 17, 18
        '            If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
        '                strValue = "ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt)"
        '            ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
        '                strValue = "ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt))"
        '            ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
        '                strValue = "ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)"
        '            ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
        '                strValue = "Hdr.ExtendedDt"
        '            ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
        '                strValue = "Hdr.ExFactory"
        '            ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
        '                strValue = "Hdr.ConfirmDelDt"
        '            Else                                        ' 11 - Delivery Date
        '                strValue = "Hdr.DeliveryDt"
        '            End If
        '            strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
        '                "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

        '        Case 30, 31, 32, 33, 56, 51, 52, 53 ' Activity Target/Actual: 30/56 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
        '            strValue = IIf(Val(arrParamString(24)) < 50, "EstimatedDt", "ActualDt")
        '            If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
        '                strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
        '            ElseIf InStr("--32--53--", Val(arrParamString(24))) > 0 Then
        '                strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
        '            ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
        '                strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
        '            Else
        '                strValue1 = ""
        '            End If

        '            strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '                "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
        '                "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
        '                "       And POTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
        '                "       And DateAdd(d, -1, POTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
        '                "       " & strValue1 & " " & _
        '                "   ) "

        '        Case Else       ' ALL
        '            ' DO Nothing
        '    End Select
        '    ' -- End - Period ----------------------------------------

        '    ' -- Order Type ------------------------------------------
        '    If Val(arrParamString(25)) > 0 Then strQry &= " and PO.OrderType = " & (Val(arrParamString(25)) - 1) & " "
        '    ' -- End - Order Type ------------------------------------

        '    ' -- Order Status ----------------------------------------
        '    Select Case Val(arrParamString(26))
        '        Case 0                  ' 0 - Open
        '            strQry &= " And ( Convert(int,PO.Status) in (0,20) And ISNULL(Hdr.Status,0) in (0,20) ) "

        '        Case 20                 ' 20 - On Hold
        '            strQry &= " And ( (Convert(int,PO.Status) = 20 And ISNULL(Hdr.Status,0) in (0,20) ) Or (Convert(int,PO.Status) in (0,20) And ISNULL(Hdr.Status,0) = 20) ) "

        '        Case 50                  ' 50 - Cancelled
        '            strQry &= " And ((Convert(int,PO.Status) = 50 And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50) "

        '        Case 65                  ' 65 - Closed
        '            strQry &= " And ( (Convert(int,PO.Status) = 65 And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65) "

        '        Case 41        ' 41 - T & A not made
        '            strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '                "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
        '                "       And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
        '                "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
        '                "   ) "

        '        Case 50, 51, 52, 53                     ' Activity Not done: 50 - Any Activity; 51 - Inline; 52 - Mid; 53 - Final
        '            If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
        '                strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
        '            ElseIf InStr("--32--53--", Val(arrParamString(24))) > 0 Then
        '                strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
        '            ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
        '                strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
        '            Else
        '                strValue1 = ""
        '            End If

        '            strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '                "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
        '                "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
        '                "       And POTnA.ActualDt is null " & _
        '                "       " & strValue1 & " " & _
        '                "   ) "

        '        Case 78        ' 78 - Intial Consolidation not done
        '            strQry &= " And Hdr.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
        '                "                   Where vslItm.POItemHdrRowID = Hdr.pRowID) "

        '        Case Else       ' ALL
        '            ' DO Nothing
        '    End Select
        '    ' -- End - Order Status ----------------------------------

        '    ' -- PO Level --------------------------------------------
        '    If Trim(arrParamString(27)) <> "" Then
        '        strQry &= " And PO.POLevelID = '" & Trim(arrParamString(27)) & "' "
        '    End If
        '    ' -- End - PO Level --------------------------------------

        '    ' -- Search ----------------------------------------------
        '    If Trim(arrParamString(46)) <> "" Then
        '        strValue = Trim(arrParamString(46))
        '        Select Case Val(arrParamString(30))
        '            Case 11             ' 11 - PO
        '                strQry &= " And (PO.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or PO.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or PO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or PO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "   ) "

        '            Case 12             ' 12 - Customer
        '                strQry &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " ) "

        '            Case 13             ' 13 - Vendor
        '                strQry &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "   ) "

        '            Case 14             ' 14 - Team
        '                strQry &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "   ) "

        '            Case 21             ' 21 - Item
        '                strQry &= " And ( Hdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '                    "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
        '                    "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
        '                    "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
        '                    "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
        '                    "           Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
        '                    "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
        '                    "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "                   ) " & _
        '                    "           ) " & _
        '                    "   ) "
        '            Case 22             ' 22 - Voyage
        '                strQry &= " And ( Hdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "   ) "

        '            Case Else           ' ALL
        '                strQry &= " And (PO.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or PO.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or PO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or PO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '                    "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
        '                    "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
        '                    "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
        '                    "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
        '                    "           Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
        '                    "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
        '                    "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    "                   ) " & _
        '                    "           ) " & _
        '                    " Or Hdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
        '                    " Or GenColor.MainDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '                    "   ) "
        '        End Select
        '    End If
        '    ' -- End - Search ----------------------------------------

        '    ' -- Selection Criteria ----------------------------------
        '    ' Customer; Buyer; Department; Customer Country
        '    If Trim(arrParamString(81)) <> "" Then strQry &= " And PO.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        '    If Trim(arrParamString(83)) <> "" Then strQry &= " And PO.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
        '    If Trim(arrParamString(84)) <> "" Then strQry &= " And PO.DeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
        '    If Trim(arrParamString(85)) <> "" Then strQry &= " And PO.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
        '        " Where aAddr.AssoID = PO.CustomerID And aAddr.AddrType = '01' " & _
        '        "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

        '    ' Vendor; Vendor Contact; Vendor Country
        '    If Trim(arrParamString(82)) <> "" Then strQry &= " And (Case When Convert(int, PO.POType) < 20 Then ISNULL(PO.VendorID,'') Else ISNULL(PO.CompanyID,'') End) " & _
        '        " " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
        '    If Trim(arrParamString(86)) <> "" Then strQry &= " And PO.MerchID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
        '    If Trim(arrParamString(87)) <> "" Then strQry &= " And (Case When Convert(int, PO.POType) < 20 Then ISNULL(PO.VendorID,'') Else ISNULL(PO.CompanyID,'') End) " & _
        '        " in (Select aAddr.AssoID From AssoAddress aAddr " & _
        '        " Where aAddr.AssoID = PO.VendorID And aAddr.AddrType = '01' " & _
        '        "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & " ) "

        '    ' Product Category
        '    If Trim(arrParamString(88)) <> "" Then strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '        " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
        '        " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
        '        " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
        '        " Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
        '        "   And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & " ) "

        '    ' Product
        '    If Trim(arrParamString(89)) <> "" Then strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '        " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
        '        " Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
        '        "   And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ") ") & " ) "

        '    ' Team; MR; QR; LR; QPA
        '    If Trim(arrParamString(90)) <> "" Then strQry &= " And PO.TeamID  " & IIf(InStr(Trim(LCase(arrParamString(90))), "null") > 0, " is null ", "in(" & Trim(arrParamString(90)) & ")")
        '    If Trim(arrParamString(91)) <> "" Then strQry &= " And PO.MRTeam " & IIf(InStr(Trim(LCase(arrParamString(91))), "null") > 0, " is null ", "in(" & Trim(arrParamString(91)) & ")")
        '    If Trim(arrParamString(92)) <> "" Then strQry &= " And PO.QRID " & IIf(InStr(Trim(LCase(arrParamString(92))), "null") > 0, " is null ", "in(" & Trim(arrParamString(92)) & ")")
        '    If Trim(arrParamString(93)) <> "" Then strQry &= " And PO.LRID " & IIf(InStr(Trim(LCase(arrParamString(93))), "null") > 0, " is null ", "in(" & Trim(arrParamString(93)) & ")")
        '    If Trim(arrParamString(94)) <> "" Then strQry &= " And PO.QPAID " & IIf(InStr(Trim(LCase(arrParamString(94))), "null") > 0, " is null ", "in(" & Trim(arrParamString(94)) & ")")

        '    ' Season; Currency; Price Term; Payment Term; Shipment Term
        '    If Trim(arrParamString(95)) <> "" Then strQry &= " And PO.SeasonID  " & IIf(InStr(Trim(LCase(arrParamString(95))), "null") > 0, " is null ", "in(" & Trim(arrParamString(95)) & ")")
        '    If Trim(arrParamString(96)) <> "" Then strQry &= " And PO.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(96))), "null") > 0, " is null ", "in(" & Trim(arrParamString(96)) & ")")
        '    If Trim(arrParamString(97)) <> "" Then strQry &= " And PO.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(97))), "null") > 0, " is null ", "in(" & Trim(arrParamString(97)) & ")")
        '    If Trim(arrParamString(98)) <> "" Then strQry &= " And PO.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(98))), "null") > 0, " is null ", "in(" & Trim(arrParamString(98)) & ")")
        '    If Trim(arrParamString(99)) <> "" Then strQry &= " And PO.ShipmentTerms " & IIf(InStr(Trim(LCase(arrParamString(99))), "null") > 0, " is null ", "in(" & Trim(arrParamString(99)) & ")")

        '    ' Ship Via
        '    If Trim(arrParamString(100)) <> "" Then strQry &= " And Hdr.ShipModeID  " & IIf(InStr(Trim(LCase(arrParamString(100))), "null") > 0, " is null ", "in(" & Trim(arrParamString(100)) & ")")
        '    If Trim(arrParamString(101)) <> "" Then strQry &= " And Hdr.PortOfLoadingID  " & IIf(InStr(Trim(LCase(arrParamString(101))), "null") > 0, " is null ", "in(" & Trim(arrParamString(101)) & ")")
        '    If Trim(arrParamString(102)) <> "" Then strQry &= " And Hdr.PortOfDischargeID  " & IIf(InStr(Trim(LCase(arrParamString(102))), "null") > 0, " is null ", "in(" & Trim(arrParamString(102)) & ")")
        '    ' -- End - Selection Criteria ----------------------------
        '    ' == End - Advance Search ======================================================================

        '    ' --- To Load POs having Balance Qty to Ship ----------------
        '    strQry = " Select tbl.POID, tbl.POTypeID, tbl.PONO, tbl.IIPONo, tbl.ReciptDate, tbl.BuyerPODt, tbl.POLevelDescr,tbl.POColorID, " & _
        '        " tbl.DeliveryDt, tbl.ConfirmDelDt, tbl.ShipTargetDt, tbl.ExFactory, tbl.ExtendedDt, tbl.InDCDate, tbl.InStoreDate, " & _
        '        " tbl.NoOfExtension, tbl.LatestDelDt, tbl.ETD, " & _
        '        " tbl.POStatus, tbl.ItemStatus, tbl.OrderType, tbl.POItemStatus, " & _
        '        " tbl.SetItemID, tbl.ItemSet,tbl.ItemNo, tbl.POHdrRowID, tbl.CustomerItemRef, " & _
        '        " tbl.CustomerItemRef2, " & _
        '        " tbl.CustomerItemDescr, tbl.VendorItemRef, tbl.ColorID, tbl.Color, tbl.OrderQty, tbl.Price, " & _
        '        " tbl.CustomerID, tbl.Customer, tbl.BuyerName, tbl.Department, tbl.VendorID, tbl.Vendor, tbl.VendorContact, " & _
        '        " tbl.TeamID, tbl.Team, tbl.TeamCoOrdinator, tbl.MRTeam, tbl.MR, tbl.LRID, tbl.LR, " & _
        '        " tbl.QRID, tbl.QR, tbl.QPAID, tbl.QPA, tbl.ShipModeDescr, tbl.ShipmentTerm, " & _
        '        " tbl.PortofLoading, tbl.PortofDischarge, tbl.FinalDestinaton, " & _
        '        " tbl.CurrDescr, tbl.PayTermDescr, tbl.PriceTermDescr, tbl.SeasonDescr, " & _
        '        " tbl.ShipToDescr, tbl.BillToDescr, " & _
        '        " tbl.ShippedTD, tbl.InspectedTD, tbl.AutoApprove " & _
        '        " From (" & strQry & ") tbl " & _
        '        " Where tbl.OrderQty > tbl.ShippedTD "
        '    If CommonFxn.GetValidationValue(38) < 2 Then
        '        strQry &= "And tbl.InspectedTD > tbl.ShippedTD "
        '    End If
        '    strQry &= " Order By tbl.POID "
        '    ' --------------------------------------------------------
        '    DataSet = CommonFxn.GetData(strQry)
        '    FillDetailV1 = DataSet.Tables(0)

        '    ' --- To Compute Total Number of Pages ----------------------
        '    Dim intRemainder As Integer
        '    intRemainder = 0
        '    intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
        '    If intRemainder > 0 Then intTotalPages += 1
        '    intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
        '    ' --------------------------------------------------------
        'End Function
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
            sbScript.Append(" InitJS('POHelp', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
