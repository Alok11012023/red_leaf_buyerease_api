Namespace BuyerEaseBH

    Partial Class POSOHelp
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet
        Public dtPOHdr, dtSODtl As DataTable

        Public strOptionID, strPOID, strPOItemHdrID, strPOTypeID, strPOTypeDescr, strParamText, strParamString, arrParamString() As String
        Public intPageSize, intDtFormat, intSelectedPage, intTotalPages As Integer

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
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strPOID = Trim(Request("POID"))
            strPOItemHdrID = Trim(Request("POItemHdrID"))
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.GLogin)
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

            If Not GetPOHeader() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            If Not Page.IsPostBack Then btnSearchGo_ServerClick(sender, e)
            dtSODtl = FillDetail()
            Me.Title = "Select Item from Sales Order"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Load PO Header "
        Private Function GetPOHeader() As Boolean
            Dim strQry As String

            If CommonFxn.User.ContactType > 0 Then Return False

            ' ------ Load PO Details ------------------------------------------------
            strQry = " Select POHdr.pRowID As POID, POHdr.POType, " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.IIPONo, POHdr.ReciptDate, " & _
                " POHdr.OrderType, POHdr.Status, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                " POHdr.VendorID, vend.DisplayName As VendorName, "
            If Trim(strPOItemHdrID) <> "" Then
                strQry &= " ISNULL(POItemHdr.ItemID,'') As ItemID, itm.ItemNo, itm.ItemDescr, " & _
                    " ISNULL(POItemHdr.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, "
            Else
                strQry &= " Convert(char(10), '') As ItemID, Convert(varchar(50), '') As ItemNo, Convert(varchar(500), '') As ItemDescr, " & _
                    " Convert(char(10), '') As ColorID, Convert(varchar(100), '') As ColorDescr, "
            End If
            strQry &= " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(POHdr.QRID,'') As QRID, " & _
               " ISNULL(POHdr.LRID,'') As LRID, ISNULL(POHdr.QPAID,'') As QPAID " & _
               " From POHdr " & _
               " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
               " Inner Join AssoHeader co on co.pRowID = POHdr.CompanyID "
            If Trim(strPOItemHdrID) <> "" Then
                strQry &= " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID And POItemHdr.pRowID = '" & strPOItemHdrID & "' " & _
                    " Inner Join ItemMst itm on itm.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst gdColor on gdColor.pGenRowID = POItemHdr.ColorID "
            End If
            strQry &= " Where POHdr.pRowID = '" & strPOID & "' And Convert( int, POHdr.POType) > 50 "
            DataSet = CommonFxn.GetData(strQry)
            dtPOHdr = DataSet.Tables(0)
            If dtPOHdr.Rows.Count < 1 Then Return False
            ' ------------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Load & Display Sales Order Data "
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strValue As String

            '------------Load SO Item details----------------------------
            strQry = " Select ISNULL(POHdr.pRowID,'') As POID, POHdr.POType, " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS PONO, " & _
                " ISNULL(POHdr.IIPONo,'') As IIPONo, POHdr.ReciptDate, POHdr.BuyerPODt, " & _
                " ISNULL(gdPOLevel.MainDescr,'') As POLevelDescr, POHdr.ColorID as POColorID, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, POItemHdr.InDCDate, POItemHdr.InStoreDate, " & _
                " ISNULL((Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "                   Where DlyExtn.POItemHdrID = POItemHdr.pRowID),0) As NoOfExtension, " & _
                " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) As LatestDelDt, " & _
                " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) As ETD, " & _
                " POHdr.Status as POStatus, POItemHdr.Status as ItemStatus, POHdr.OrderType, " & _
                " POItemStatus = (Case When POItemHdr.Status > 0 Then POItemHdr.Status Else Convert(int,POHdr.status) End), " & _
                " POHdr.CustomerID, ISNULL(Cust.DisplayName,'') As CustomerName, " & _
                " ISNULL(AssoBuy.DisplayName,'') As BuyerName, ISNULL(Dept.MainDescr,'') as Department, " & _
                " ISNULL(POHdr.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') as Team, ISNULL(teamCo.UserName,'') As TeamCoOrdinator, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(umMR.UserName,'') as MR, " & _
                " ISNULL(POHdr.LRID,'') As LRID, ISNULL(umLR.UserName,'') as LR, " & _
                " ISNULL(POHdr.QRID,'') As QRID, ISNULL(umQR.UserName,'') as QR, " & _
                " ISNULL(POHdr.QPAID,'') As QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
                " CurrDescr = (Case When ISNULL(GenC.Abbrv,'') = '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                " ISNULL(POItemHdr.pRowID,'') as POItemHdrRowID, ISNULL(POItemHdr.ItemID,'') As SetItemID, " & _
                " POItemHdr.ItemSet, ISNULL(HdrItm.ItemNo,'') As SetItemNo, ISNULL(HdrColor.MainDescr,'') as SetColor, " & _
                " ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, " & _
                " ISNULL(POItemHdr.CustomerItemRef2,'') As CustomerItemRef2, " & _
                " ISNULL(POItemHdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef, " & _
                " " & _
                " ISNULL(POItemDtl.pRowID,'') as POItemDtlRowID, ISNULL(POItemDtl.ItemID,'') As ItemID, " & _
                " ISNULL(Itm.ItemNo,'') As ItemNo, ISNULL(Itm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(POItemHdr.ColorID,'') as ColorID, ISNULL(GenColor.MainDescr,'') as Color, " & _
                " ISNULL(POItemHdr.Qty,0) As SetQty, ISNULL(POItemHdr.Qty*POItemDtl.QtySet,0) As OrderQty,  ISNULL(POItemHdr.Price,0) As Price, " & _
                " ISNULL((Select OrderedQty = Sum(Case When Convert(int, AnyPOHdr.Status) <= 20 And AnyPOItemHdr.Status <= 20 Then AnyPOItemHdr.Qty Else AnyPOItemHdr.ShippedQty End) " & _
                " 	    From POItemHdr AnyPOItemHdr " & _
                " 	    Inner Join POHdr AnyPOHdr on AnyPOHdr.pRowID = AnyPOItemHdr.POID And Convert(int, AnyPOHdr.POType) > 50 " & _
                " 	    Where AnyPOItemHdr.SOItemDtlID = POItemDtl.pRowID),0) As OrderedTD " & _
                " From POHdr " & _
                " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " Left Join ItemMst HdrItm On HdrItm.pRowID = POItemHdr.ItemID " & _
                " Left Join ItemMst Itm On Itm.pRowID = POItemDtl.ItemID " & _
                " Left join GenMst hdrColor On hdrColor.pGenRowID = POItemHdr.ColorID and hdrColor.GenID = '010' " & _
                " Left join GenMst GenColor On GenColor.pGenRowID = POItemDtl.ColorID and GenColor.GenID = '010' " & _
                " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = POHdr.POLevelID " & _
                " Where Convert(int, POHdr.POType) Between 20 And 30 " & _
                "       And Convert(int, POHdr.Status) <= 20 And POItemHdr.Status <= 20 " & _
                "       And POHdr.CompanyID = '" & Trim(dtPOHdr.Rows(0).Item("CompanyID")) & "' "

            If Trim(dtPOHdr.Rows(0).Item("ItemID")) <> "" Then
                strQry &= " And POItemDtl.ItemID = '" & Trim(dtPOHdr.Rows(0).Item("ItemID")) & "' "
                If Trim(dtPOHdr.Rows(0).Item("ColorID")) <> "" Then
                    strQry &= " And POItemDtl.ColorID = '" & Trim(dtPOHdr.Rows(0).Item("ColorID")) & "' "
                End If
            End If
            ' Not Added in this PO
            strQry &= " And POItemDtl.pRowID not in (Select thisPOItemHdr.SOItemDtlID From POItemHdr thisPOItemHdr " & _
                "               Where thisPOItemHdr.POID = '" & dtPOHdr.Rows(0).Item("POID") & "' " & _
                "               And thisPOItemHdr.SOItemDtlID = POItemDtl.pRowID)  "

            If Trim(strProcRange) <> "" Then strQry &= " And Hdr.pRowID in (" & strProcRange & ") "

            ' == Advance Search ============================================================================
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

                Case 30, 50                         ' 30 - Not Done; 50 - Done
                    strValue = IIf(Val(arrParamString(24)) < 50, "POTnA.EstimatedDt", "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)")
                    strQry &= " And POItemDtl.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "   Where POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "       And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "   ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strQry &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(26))
                Case 0                  ' 0 - Open
                    strQry &= " And ( Convert(int,POHdr.Status) in (0,20) And ISNULL(POItemHdr.Status,0) in (0,20) ) "

                Case 20                 ' 20 - On Hold
                    strQry &= " And ( (Convert(int,POHdr.Status) = 20 And ISNULL(POItemHdr.Status,0) in (0,20) ) Or (Convert(int,POHdr.Status) in (0,20) And ISNULL(POItemHdr.Status,0) = 20) ) "

                Case 41                 ' 41 - T & A not made
                    strQry &= " And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) "

                Case 50                 ' 50 - Any Activity Not done
                    strQry &= " And POItemDtl.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "   Where POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActualDt is null ) "

                Case 78        ' 78 - Intial Consolidation not done
                    strQry &= " And Hdr.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "                   Where vslItm.POItemHdrRowID = Hdr.pRowID) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(27)) <> "" Then
                strQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(27)) & "' "
            End If
            ' -- End - PO Level --------------------------------------

            ' -- Search ----------------------------------------------
            strValue = IIf(Trim(arrParamString(46)) = "", Trim(txtSearch.Value), Trim(arrParamString(46)))
            If Trim(strValue) <> "" Then
                strQry &= " And ( Cust.DisplayName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or AssoBuy.DisplayName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or Dept.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or Team.TeamDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or teamCo.UserName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or umMR.UserName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or umLR.UserName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or umQR.UserName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or umQPA.UserName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        " Or Itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "' " & _
                        " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "' " & _
                        " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or GenColor.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " ) "
                '    strQry &= " And ( POHdr.CustomerName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POHdr.BuyerName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POHdr.Department like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POHdr.Team like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POHdr.TeamCoOrdinator like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POHdr.MR like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POHdr.LR like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POHdr.QR like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POHdr.QPA like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POHdr.IIPONo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                '        " Or POItemDtl.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                '        " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "' " & _
                '        " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " Or GenColor.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '        " ) "
            End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.CustomerID  ", Trim(arrParamString(81)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.BuyerID  ", Trim(arrParamString(83)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.DeptID  ", Trim(arrParamString(84)))
            strQry &= FrontObject.GetMultiSelectionHelp(" aAddr.CountryID  ", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE## )")

            ' Company
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.CompanyID  ", Trim(arrParamString(82)))

            ' Product Category
            strQry &= FrontObject.GetMultiSelectionHelp(" gdSC.chrVal1  ", Trim(arrParamString(86)), "itm.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where gdProd.pGenRowID = itm.ProdID  ##WHERE## )")
            ' Product
            If Trim(arrParamString(87)) <> "" Then strQry &= " And Itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ")")

            ' Team; MR; QR; LR; QPA
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.TeamID  ", Trim(arrParamString(88)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.MRTeam  ", Trim(arrParamString(89)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.QRID  ", Trim(arrParamString(90)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.LRID  ", Trim(arrParamString(91)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.QPAID  ", Trim(arrParamString(92)))

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.SeasonID  ", Trim(arrParamString(93)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.CurrencyID  ", Trim(arrParamString(94)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.PriceTermID  ", Trim(arrParamString(95)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.PaymentID  ", Trim(arrParamString(96)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POHdr.ShipmentTerms  ", Trim(arrParamString(97)))
            
            ' Ship Via
            strQry &= FrontObject.GetMultiSelectionHelp(" POItemHdr.ShipModeID  ", Trim(arrParamString(98)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POItemHdr.PortOfLoadingID  ", Trim(arrParamString(99)))
            strQry &= FrontObject.GetMultiSelectionHelp(" POItemHdr.PortOfDischargeID  ", Trim(arrParamString(100)))
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            ' --- To Load POs having Balance Qty to Ship ----------------
            strQry = " Select tbl.POID, tbl.POType, tbl.PONO, tbl.IIPONo, tbl.ReciptDate, tbl.BuyerPODt, tbl.POLevelDescr, tbl.POColorID, " & _
                " tbl.DeliveryDt, tbl.ConfirmDelDt, tbl.ExFactory, tbl.ExtendedDt, tbl.InDCDate, tbl.InStoreDate, " & _
                " tbl.NoOfExtension, tbl.LatestDelDt, tbl.ETD, " & _
                " tbl.POStatus, tbl.ItemStatus, tbl.OrderType, tbl.POItemStatus, " & _
                " tbl.CustomerID, tbl.CustomerName, tbl.BuyerName, tbl.Department, " & _
                " tbl.TeamID, tbl.Team, tbl.TeamCoOrdinator, tbl.MRTeam, tbl.MR, tbl.LRID, tbl.LR, " & _
                " tbl.QRID, tbl.QR, tbl.QPAID, tbl.QPA, tbl.CurrDescr, " & _
                " tbl.POItemHdrRowID, tbl.SetItemID, tbl.ItemSet, tbl.SetItemNo, tbl.SetColor, " & _
                " tbl.CustomerItemRef, tbl.CustomerItemRef2, tbl.CustomerItemDescr, tbl.VendorItemRef, " & _
                " tbl.POItemDtlRowID, tbl.ItemID, tbl.ItemNo, tbl.ItemDescr, tbl.ColorID, tbl.Color, " & _
                " tbl.SetQty, tbl.OrderQty, tbl.Price, tbl.OrderedTD " & _
                " From (" & strQry & ") tbl Where tbl.OrderQty > tbl.OrderedTD " & _
                " Order By tbl.POID, tbl.POItemHdrRowID, tbl.POItemDtlRowID "
            ' --------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            FillDetail = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages -------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ---------------------------------------------------------
        End Function
        Public Sub FillGrid()
            Dim intLoop As Integer
            Dim strParam, strLastPOID, strBPOAnchor, strPOIAnchor, strPORef, strItemRef, strItemBody, strTooltip As String

            strParam = "" : strLastPOID = ""

            If IsNothing(dtSODtl) Then Exit Sub

            Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<TR>")
            Response.Write("<TD colspan='2' valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Sales Order No.</TD>")
            Response.Write("<TD colspan='2' valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Customer<br />Reference</TD>")
            Response.Write("<TD colspan='2' valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item<br />Description</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Sales Order<br />Quantity</TD>")
            Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Ordered<br />Till Date</TD>")
            Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Balance<br />To Order</TD>")

            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>PO<br />Date</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Customer</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Department</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~24")) & "</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~21")) & "</TD>")
            Response.Write("</TR>")

            Dim strValue, strValue2 As String
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For intLoop = intStartRow To dtSODtl.Rows.Count - 1
                If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strBPOAnchor = "javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtSODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtSODtl.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")"
                strPOIAnchor = "javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtSODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtSODtl.Rows(intLoop).Item("POItemHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtSODtl.Rows(intLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")"
                ' ------ Build PO Ref -----------------------
                strPORef = IIf(Trim(dtSODtl.Rows(intLoop).Item("PONo")) = "", Trim(dtSODtl.Rows(intLoop).Item("IIPONo")), Trim(dtSODtl.Rows(intLoop).Item("PONo")))
                ' -------------------------------------------

                ' ------ Build Item Ref ---------------------
                strItemRef = ""
                If Trim(dtSODtl.Rows(intLoop).Item("CustomerItemRef")) <> "" Then
                    strItemRef &= Trim(dtSODtl.Rows(intLoop).Item("CustomerItemRef"))
                ElseIf Trim(dtSODtl.Rows(intLoop).Item("SetItemID")) = "" Then
                    strItemRef &= Trim(dtSODtl.Rows(intLoop).Item("ItemSet"))
                Else
                    strItemRef &= FrontObject.removeZeros(dtSODtl.Rows(intLoop).Item("SetItemNo"), 2)
                End If
                If Trim(dtSODtl.Rows(intLoop).Item("SetColor")) <> "" Then strItemRef &= " (" & Trim(dtSODtl.Rows(intLoop).Item("SetColor")) & ")"
                ' -------------------------------------------

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(dtSODtl.Rows(intLoop).Item("PONo")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtSODtl.Rows(intLoop).Item("POType")) > 50, "76~31~16", "76~21~16"))) & " No.:</b> " & Replace(Trim(dtSODtl.Rows(intLoop).Item("PONo")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtSODtl.Rows(intLoop).Item("POType")) > 50, "72~31~21", "76~21~21"))) & ":</b> " & Trim(dtSODtl.Rows(intLoop).Item("IIPONO")) & "<br />"
                strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtSODtl.Rows(intLoop).Item("IIPONO")), 3) & "<br />"
                strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtSODtl.Rows(intLoop).Item("ItemNo")), 2)), "'", "&#039;")
                If Trim(dtSODtl.Rows(intLoop).Item("Color")) <> "" Then strItemBody &= " (" & Replace(Trim(dtSODtl.Rows(intLoop).Item("Color")), "'", "&#039;") & ")"
                If Trim(dtSODtl.Rows(intLoop).Item("ItemDescr")) <> "" Then strItemBody &= "<b>Item Description:</b> " & Replace(Replace(Replace(Trim(dtSODtl.Rows(intLoop).Item("ItemDescr")), "'", "&#039;"), Chr(13), "<br />"), Chr(10), "") & "<br />"
                strItemBody &= "<br />"

                If Trim(dtSODtl.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtSODtl.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                If Trim(dtSODtl.Rows(intLoop).Item("CustomerItemRef2")) <> "" Then strItemBody &= "<bArticle No.:</b> " & Replace(Trim(dtSODtl.Rows(intLoop).Item("CustomerItemRef2")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>Set No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtSODtl.Rows(intLoop).Item("SetItemNo")), 2)), "'", "&#039;")
                If Trim(dtSODtl.Rows(intLoop).Item("SetColor")) <> "" Then strItemBody &= " (" & Replace(Trim(dtSODtl.Rows(intLoop).Item("SetColor")), "'", "&#039;") & ")"
                strItemBody &= "<br />"
                If Trim(dtSODtl.Rows(intLoop).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Customer Item Description:</b> " & Replace(Replace(Replace(Trim(dtSODtl.Rows(intLoop).Item("CustomerItemDescr")), "'", "&#039;"), Chr(13), "<br />"), Chr(10), "") & "<br />"
                strItemBody &= "<br />"


                If dtSODtl.Rows(intLoop).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtSODtl.Rows(intLoop).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                If dtSODtl.Rows(intLoop).Item("POColorID") < 2 Then strItemBody &= "PO Color is <b>" & IIf(dtSODtl.Rows(intLoop).Item("POColorID") = 0, "Red", "Yellow") & "</b><br />"
                If Trim(dtSODtl.Rows(intLoop).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Trim(dtSODtl.Rows(intLoop).Item("POLevelDescr")) & "<br />"
                If dtSODtl.Rows(intLoop).Item("POStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>PO is " & FrontObject.PurchaseOrderStatus(Val(dtSODtl.Rows(intLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</b></span><br />"
                End If
                If dtSODtl.Rows(intLoop).Item("ItemStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>Item is " & FrontObject.PurchaseOrderStatus(Val(dtSODtl.Rows(intLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</b></span><br />"
                End If
                strItemBody &= "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtSODtl.Rows(intLoop).Item("POItemStatus") = 65, "Closed", IIf(dtSODtl.Rows(intLoop).Item("POItemStatus") = 50, "Cancel", IIf(dtSODtl.Rows(intLoop).Item("POItemStatus") = 20, "On Hold", ""))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------


                Response.Write("<tr>")
                ' PO Status Icon
                Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderBottom'>")
                If strLastPOID <> dtSODtl.Rows(intLoop).Item("POID") Then
                    strValue = FrontObject.PurchaseOrderStatus(Val(dtSODtl.Rows(intLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                    strValue2 = FrontObject.PurchaseOrderStatus(Val(dtSODtl.Rows(intLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                    Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Buyer or Temporary PO No
                Response.Write("<td " & strTooltip & " align=left valign=top class='BorderRight BorderBottom'>")
                If strLastPOID <> dtSODtl.Rows(intLoop).Item("POID") Then
                    Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                    Response.Write(strPORef & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Item Status Icon
                Response.Write("<td " & strTooltip & " align=left valign=top class='BorderBottom'>")
                strValue = FrontObject.PurchaseOrderStatus(Val(dtSODtl.Rows(intLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                strValue2 = FrontObject.PurchaseOrderStatus(Val(dtSODtl.Rows(intLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Response.Write("</td>")

                ' Customer Item Ref Or Set No
                Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align=left valign=top>")
                Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                Response.Write(strItemRef & "</a>&nbsp;</td>")

                strParam = dtSODtl.Rows(intLoop).Item("POItemDtlRowID") _
                    & "~" & dtSODtl.Rows(intLoop).Item("OrderQty") - dtSODtl.Rows(intLoop).Item("OrderedTD")


                'If dtSODtl.Rows(intLoop).Item("POStatus") > 0 Then
                '    Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtSODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>")
                'ElseIf Trim(strPOID) = "" Then
                '    Response.Write("<a class='AncHomePage'  href='javascript:SelectPO(" & Chr(34) & dtSODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Trim(dtSODtl.Rows(intLoop).Item("PONO")) = "", Trim(dtSODtl.Rows(intLoop).Item("IIPONO")), Trim(dtSODtl.Rows(intLoop).Item("PONO"))) & Chr(34) & ", " & Chr(34) & strParam & Chr(34) & ")'>")
                'ElseIf strLastPOID <> dtSODtl.Rows(intLoop).Item("POID") Then
                '    Response.Write("<a class='AncHomePage'  href='javascript:selectme(" & Chr(34) & strParam & Chr(34) & ")'>")
                'End If

                ' Item Code
                Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom ' align=left valign=top>")
                If dtSODtl.Rows(intLoop).Item("POItemStatus") > 0 Then
                    Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                Else
                    Response.Write("<a class='AncHomePage' href='javascript:selectme(" & Chr(34) & strParam & Chr(34) & ")'>")
                End If
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    Response.Write(Trim(dtSODtl.Rows(intLoop).Item("ItemNo")))
                Else
                    Response.Write(FrontObject.removeZeros(dtSODtl.Rows(intLoop).Item("ItemNo"), 2))
                End If
                If Trim(dtSODtl.Rows(intLoop).Item("Color")) <> "" Then Response.Write(" (" & Trim(dtSODtl.Rows(intLoop).Item("Color")) & ")")
                Response.Write("</a>&nbsp;</td>")

                ' Item Description
                Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom ' align=left valign=top>")
                If dtSODtl.Rows(intLoop).Item("POItemStatus") > 0 Then
                    Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                Else
                    Response.Write("<a class='AncHomePage' href='javascript:selectme(" & Chr(34) & strParam & Chr(34) & ")'>")
                End If
                Response.Write(Replace(Replace(Replace(Trim(dtSODtl.Rows(intLoop).Item("ItemDescr")), "'", "&#039;"), Chr(13), "<br />"), Chr(10), "") & "</a>&nbsp;</td>")

                ' Order Qty
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Format(dtSODtl.Rows(intLoop).Item("OrderQty"), "##,##0.####") & "&nbsp;</TD>")

                ' Shipped-T-D
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Format(dtSODtl.Rows(intLoop).Item("OrderedTD"), "##,##0.####") & "&nbsp;</TD>")

                ' Balance = Order Qty - Shipped-T-D
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Format(dtSODtl.Rows(intLoop).Item("OrderQty") - dtSODtl.Rows(intLoop).Item("OrderedTD"), "##,##0.####") & "&nbsp;</TD>")

                ' PO Date
                Response.Write("<td align='center' valign=top class='BorderRight BorderBottom questext2'>")
                Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                If Not IsDBNull(dtSODtl.Rows(intLoop).Item("BuyerPODt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("BuyerPODt"), intDtFormat, True))
                ElseIf Not IsDBNull(dtSODtl.Rows(intLoop).Item("ReciptDate")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("ReciptDate"), intDtFormat, True))
                Else
                    Response.Write("- N A -")
                End If
                Response.Write("</a>&nbsp;</td>")

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Not IsDBNull(dtSODtl.Rows(intLoop).Item("ExtendedDt")) Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>" & FrontObject.ConvertInt2String(dtSODtl.Rows(intLoop).Item("NoOfExtension")) & " Extention:</b> " _
                    & CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("ExtendedDt"), intDtFormat, True, False) _
                    & "</span><br />"
                End If
                If Not IsDBNull(dtSODtl.Rows(intLoop).Item("ETD")) Then strItemBody &= "<b>ETD:</b> " & CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("ETD"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtSODtl.Rows(intLoop).Item("ConfirmDelDt")) Then
                    strItemBody &= "<span " & IIf(IsDBNull(dtSODtl.Rows(intLoop).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>Conf. Delivery:</b> " & CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
                End If
                If Not IsDBNull(dtSODtl.Rows(intLoop).Item("ExFactory")) Then strItemBody &= "<b>Ex-Factory:</b> " & CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtSODtl.Rows(intLoop).Item("DeliveryDt")) Then strItemBody &= "<b>Delivery:</b> " & CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("DeliveryDt"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtSODtl.Rows(intLoop).Item("InStoreDate")) Then strItemBody &= "<b>In-Store:</b> " & CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("InStoreDate"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtSODtl.Rows(intLoop).Item("InDCDate")) Then strItemBody &= "<b>In-DC:</b> " & CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("InDCDate"), intDtFormat, True, False) & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                If Trim(dtSODtl.Rows(intLoop).Item("MR")) <> "" Then strItemBody &= "<b>M R:</b> " & Replace(Trim(dtSODtl.Rows(intLoop).Item("MR")), "'", "&#039;") & "<br />"
                If Trim(dtSODtl.Rows(intLoop).Item("BuyerName")) <> "" Then strItemBody &= "<b>Buyer:</b> " & Replace(Trim(dtSODtl.Rows(intLoop).Item("BuyerName")), "'", "&#039;") & "<br />"
                strItemBody &= "<br />"

                If Trim(dtSODtl.Rows(intLoop).Item("Team")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & ":</b> " & Replace(Trim(dtSODtl.Rows(intLoop).Item("Team")), "'", "&#039;") & "<br />"
                If Trim(dtSODtl.Rows(intLoop).Item("TeamCoOrdinator")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & ":</b> " & Replace(Trim(dtSODtl.Rows(intLoop).Item("TeamCoOrdinator")), "'", "&#039;") & "<br />"
                If Trim(dtSODtl.Rows(intLoop).Item("LR")) <> "" Then strItemBody &= "<b>L R:</b> " & Replace(Trim(dtSODtl.Rows(intLoop).Item("LR")), "'", "&#039;") & "<br />"
                If Trim(dtSODtl.Rows(intLoop).Item("QR")) <> "" Then strItemBody &= "<b>Q R:</b> " & Replace(Trim(dtSODtl.Rows(intLoop).Item("QR")), "'", "&#039;") & "<br />"
                If Trim(dtSODtl.Rows(intLoop).Item("QPA")) <> "" Then strItemBody &= "<b>Q P A:</b> " & Replace(Trim(dtSODtl.Rows(intLoop).Item("QPA")), "'", "&#039;") & "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtSODtl.Rows(intLoop).Item("POItemStatus") = 65, "Closed", IIf(dtSODtl.Rows(intLoop).Item("POItemStatus") = 50, "Cancel", IIf(dtSODtl.Rows(intLoop).Item("POItemStatus") = 20, "On Hold", ""))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align='left' valign=top>")
                Response.Write(Trim(dtSODtl.Rows(intLoop).Item("CustomerName")) & "&nbsp;</TD>")

                Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align='left' valign=top>")
                Response.Write(Trim(dtSODtl.Rows(intLoop).Item("Department")) & "&nbsp;</TD>")

                ' Ex-Factory
                Response.Write("<td " & strTooltip & " align='center' valign=top class='BorderRight BorderBottom '>")
                Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                If Not IsDBNull(dtSODtl.Rows(intLoop).Item("ExFactory")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("ExFactory"), intDtFormat, True))
                ElseIf Not IsDBNull(dtSODtl.Rows(intLoop).Item("LatestDelDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("LatestDelDt"), intDtFormat, True))
                ElseIf Not IsDBNull(dtSODtl.Rows(intLoop).Item("DeliveryDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("DeliveryDt"), intDtFormat, True))
                Else
                    Response.Write("- N A -")
                End If
                Response.Write("</a>&nbsp;</td>")

                ' Latest Delivery Date
                Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom ' align='left' valign='top'>")
                Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                If Not IsDBNull(dtSODtl.Rows(intLoop).Item("ETD")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("ETD"), intDtFormat, True))
                ElseIf Not IsDBNull(dtSODtl.Rows(intLoop).Item("LatestDelDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("LatestDelDt"), intDtFormat, True))
                ElseIf Not IsDBNull(dtSODtl.Rows(intLoop).Item("DeliveryDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtSODtl.Rows(intLoop).Item("DeliveryDt"), intDtFormat, True))
                Else
                    Response.Write("- N A -")
                End If
                Response.Write("</a>&nbsp;</TD>")

                Response.Write("</TR>")

                strLastPOID = dtSODtl.Rows(intLoop).Item("POID")
            Next
            Response.Write("<TR><TD colspan='14' class='silver BorderPageBottom'>&nbsp;</TD></TR>")

            Response.Write("</Table>")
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
            sbScript.Append(" InitJS('POSOHELP', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
