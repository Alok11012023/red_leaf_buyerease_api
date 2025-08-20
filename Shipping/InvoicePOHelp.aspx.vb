Namespace BuyerEaseBH

    Partial Class InvoicePOHelp
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DataSet As New DataSet
        Public dtInvHdr, dtPODtl As DataTable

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

            If Not GetInvoiceHeader() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------
            dtPODtl = FillDetail()
            Me.Title = "PO Item Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Load Invoice Header "
        Private Function GetInvoiceHeader() As Boolean
            Dim strQry As String
            Dim drTemp As DataRow

            ' -------- Load Header ---------------------------------------------
            strQry = " Select InvHdr.pRowID, InvHdr.POType, InvHdr.InvNo, InvHdr.InvDt, InvHdr.Status, " & _
                " ISNULL(InvHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(InvHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(InvHdr.CompanyID, '') as CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(InvHdr.LRID,'') as LRID, ISNULL(shLR.UserName,'') As LR, " & _
                " ISNULL(InvHdr.IsShipTo,0) as IsShipTo, ISNULL(InvHdr.ShipTo,'') As ShipTo, "
            If CommonFxn.User.ContactType > 0 Then          ' Customer / Vendor
                strQry &= " 1 As TeamMode "
            Else
                strQry &= " ISNULL((Select Count(*) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' Or UserTeams.SubTeamID = InvHdr.LRID) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),0) As TeamMode "
            End If
            strQry &= " From InvoiceHdr InvHdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = InvHdr.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = InvHdr.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = InvHdr.CompanyID " & _
                " Left join SubTeamHeader shLR ON shLR.pRowID = InvHdr.LRID " & _
                " Where InvHdr.pRowID = '" & strInvoiceID & "'"
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " And InvHdr.CustomerID = '" & Trim(CommonFxn.User.ContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " And InvHdr.VendorID = '" & CommonFxn.User.ContactID & "' And (Convert(int, InvHdr.POType) < 20 Or Convert(int, InvHdr.POType) > 50) "
            End If
            DataSet = CommonFxn.GetData(strQry)
            dtInvHdr = DataSet.Tables(0)
            ' ------------------------------------------------------------------

            ' -------- Load Dummy Invoice Header -------------------------------
            If dtInvHdr.Rows.Count < 1 Then
                drTemp = dtInvHdr.NewRow()
                drTemp("pRowID") = "" : drTemp("InvNo") = "" : drTemp("InvDt") = DBNull.Value
                drTemp("Status") = "00" : drTemp("TeamMode") = 1 : drTemp("POType") = ""
                drTemp("LRID") = "" : drTemp("LR") = ""
                drTemp("CustomerID") = "" : drTemp("Customer") = ""
                drTemp("VendorID") = "" : drTemp("Vendor") = ""
                drTemp("CompanyID") = "" : drTemp("CompanyName") = ""
                drTemp("IsShipTo") = 0 : drTemp("ShipTo") = ""

                If CommonFxn.User.ContactType = 1 Then          ' Customer
                    drTemp("CustomerID") = Trim(CommonFxn.User.ContactID)
                    drTemp("Customer") = FrontObject.RetrieveInfo("AssoHeader", "pRowID = '" & Trim(CommonFxn.User.ContactID) & "'", "DisplayName")
                ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                    drTemp("VendorID") = Trim(CommonFxn.User.ContactID)
                    drTemp("Vendor") = FrontObject.RetrieveInfo("AssoHeader", "pRowID = '" & Trim(CommonFxn.User.ContactID) & "'", "DisplayName")
                End If

                dtInvHdr.Rows.Add(drTemp)
            End If
            ' ------------------------------------------------------------------

            If dtInvHdr.Rows(0).Item("TeamMode") < 1 Then Return False

            intShipperMode = CommonFxn.ShipperMode(-1)
            strInvoiceID = dtInvHdr.Rows(0).Item("pRowID")
            strCaptionConfigPrefix = "76~" & IIf(Val(dtInvHdr.Rows(0).Item("POType")) > 50, "31", "21") & "~"
            Return True
        End Function
#End Region

#Region " Load & Display PO Data "
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strView, strValue, strValue1 As String

            ' ------- Inspected-T-D - Only for Coordination Order --------
            If CommonFxn.GetValidationValue(38) = 1 Then                ' Aginst Inspection done in PO TnA
                strView = " (Case " & _
                    "   When (Select Count(*) From POItemDtl pDtl " & _
                    "           Inner Join POTnA pTnA on pTnA.POItemDtlRowID = pDtl.pRowID " & _
                    "                   And pTnA.ActivityID = 'SYS0000003' And pTnA.ActualDt is not null " & _
                    "           Where pDtl.POItemHdrID = Hdr.pRowID) > 0 " & _
                    "   Then Hdr.Qty Else 0 End) "
            Else            ' If CommonFxn.GetValidationValue(38) = 0 Then                ' Aginst QR
                strView = " ISNULL((Select MIN(ISNULL(tbl.AcceptedQty,0) / (Case When QRPO.QtySet <= 0 Then 1 Else QRPO.QtySet End)) As AcceptedSetQty " & _
                    " 	    From POItemDtl QRPO " & _
                    " 	    Left Join (Select QRP.POItemDtlRowID, Sum(QRP.AcceptedQty) As AcceptedQty From QRPOItemDtl QRP " & _
                    " 		        Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID " & _
                    "                           And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45', '50') " & _
                    " 		        Group by QRP.POItemDtlRowID) tbl On tbl.POItemDtlRowID = QRPO.pRowID " & _
                    " 	    Where QRPO.POItemHdrID = Hdr.pRowID),0) "
            End If
            ' ------------------------------------------------------------

            ' ------------Load PO Item details----------------------------
            strQry = " Select ISNULL(PO.pRowID,'') As POID, Convert(int, ISNULL(PO.POType,'')) As POTypeID, " & _
                " ISNULL(PO.IIPONo,'') As IIPONo, PO.ReciptDate, " & _
                " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                " PO.BuyerPODt, ISNULL(gdPOLevel.MainDescr,'') As POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr, " & _
                " PO.ColorID as POColorID," & _
                " Hdr.DeliveryDt, Hdr.ConfirmDelDt, ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt) As ShipTargetDt, " & _
                " Hdr.ExFactory, Hdr.ExtendedDt, Hdr.InDCDate, Hdr.InStoreDate, " & _
                " ISNULL((Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "                   Where DlyExtn.POItemHdrID = Hdr.pRowID),0) As NoOfExtension, " & _
                " ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt) As LatestDelDt, " & _
                " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)) As ETD, " & _
                " PO.Status as POStatus, Hdr.Status as ItemStatus, PO.OrderType, " & _
                " POItemStatus = (Case When Hdr.Status > 0 Then Hdr.Status Else Convert(int,PO.status) End), " & _
                " " & _
                " ISNULL(Hdr.ItemID,'') As SetItemID, Hdr.ItemSet, ISNULL(HdrItm.ItemNo,'') As ItemNo, " & _
                " ISNULL(Hdr.pRowID,'') as POHdrRowID, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, " & _
                " ISNULL(Hdr.CustomerItemRef2,'') As CustomerItemRef2, " & _
                " ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                " ISNULL(Hdr.ColorID,'') as ColorID, ISNULL(GenColor.MainDescr,'') as Color, " & _
                " ISNULL(" & IIf(dtInvHdr.Rows(0).Item("IsShipTo") > 0 And Trim(dtInvHdr.Rows(0).Item("ShipTo")) <> "", "Hdr2.OrderQty", "Hdr.Qty") & ",0) As OrderQty, " & _
                " ISNULL(Hdr.Price,0) As Price, " & _
                " " & _
                " ISNULL(PO.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') As Customer, " & _
                " ISNULL(AssoBuy.DisplayName,'') As BuyerName, ISNULL(Dept.MainDescr,'') as Department, " & _
                " ISNULL(PO.VendorID,'') As VendorID, ISNULL(Ven.DisplayName,'') As Vendor, ISNULL(Mer.DisplayName,'') As VendorContact, " & _
                " ISNULL(PO.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') As CompanyName, " & _
                " " & _
                " ISNULL(PO.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') as Team, ISNULL(teamCo.UserName,'') As TeamCoOrdinator, " & _
                " ISNULL(PO.MRTeam,'') As MRTeam, ISNULL(umMR.UserName,'') as MR, " & _
                " ISNULL(PO.LRID,'') As LRID, ISNULL(umLR.UserName,'') as LR, " & _
                " ISNULL(PO.QRID,'') As QRID, ISNULL(umQR.UserName,'') as QR, " & _
                " ISNULL(PO.QPAID,'') As QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
                " ISNULL(gdShip.MainDescr,'') As ShipModeDescr, ISNULL(GenS.MainDescr,'') As ShipmentTerm, " & _
                " ISNULL(gdLoad.MainDescr, '') PortofLoading, ISNULL(gdDisc.MainDescr, '') PortofDischarge, " & _
                " ISNULL(Hdr.Destination,'') As FinalDestinaton, " & _
                " CurrDescr = (Case When ISNULL(GenC.Abbrv,'') = '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                " ISNULL(GenPay.MainDescr,'') As PayTermDescr, ISNULL(GenP.MainDescr,'') As PriceTermDescr, ISNULL(GenSea.MainDescr,'') As SeasonDescr, " & _
                " ISNULL(AssoAddShip.DisplayName,'') as ShipToDescr, ISNULL(AssoAddBill.DisplayName,'') as BillToDescr, " & _
                " " & _
                " ISNULL((Select Sum(AnyInvItem.ShippedQty) " & _
                " 	    From InvoicePODtl AnyInvItem " & _
                " 	    Inner Join InvoiceHdr AnyInvHdr on AnyInvHdr.pRowID = AnyInvItem.InvHdrID " & _
                "         	    And AnyInvHdr.Status in ('00', '20') " & _
                "         	    " & IIf(dtInvHdr.Rows(0).Item("IsShipTo") > 0 And Trim(dtInvHdr.Rows(0).Item("ShipTo")) <> "", "And AnyInvHdr.ShipTo = Hdr2.ShipToID", "") & " " & _
                " 	    Where AnyInvItem.POItemHdrID = Hdr.pRowID),0) As ShippedTD, " & _
                " " & _
                " InspectedTD = (Case When Convert(int, PO.POType) > 20 Or " & Val(CommonFxn.GetValidationValue(38)) & " > 1 " & _
                "                       Then Hdr.Qty Else " & strView & " End), " & _
                " " & _
                " umMR.AutoApprove, "

            If CommonFxn.User.ContactType > 0 Then          ' Customer / Vendor
                strQry &= " 1 As TeamMode "
            Else
                strQry &= " ISNULL((Select Count(*) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' Or UserTeams.SubTeamID = PO.LRID) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),0) As TeamMode "
            End If
            strQry &= " From POHdr PO Inner Join POItemHdr Hdr on Hdr.POID = PO.pRowID "
            If dtInvHdr.Rows(0).Item("IsShipTo") > 0 And Trim(dtInvHdr.Rows(0).Item("ShipTo")) <> "" Then
                strQry &= " Inner Join POItemHdrShipToDtl Hdr2 on Hdr2.POItemHdrID = Hdr.pRowID " & _
                    " And Hdr2.ShipToID = '" & Trim(dtInvHdr.Rows(0).Item("ShipTo")) & "' "
            End If
            strQry &= " Left Join ItemMst HdrItm On HdrItm.pRowID = Hdr.ItemID " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = PO.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = PO.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = PO.CompanyID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = PO.BuyerID " & _
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = PO.DeptID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " Left Join AssoContact Mer On Mer.pRowID = PO.MerchID " & _
                " Left Join GenMst gdShip on gdShip.GenID = '175' And gdShip.pGenRowID = Hdr.ShipModeID " & _
                " Left join GenMst gdLoad On gdLoad.pGenRowID = Hdr.PortofLoadingID " & _
                " Left join GenMst gdDisc On gdDisc.pGenRowID = Hdr.PortofDischargeID " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = PO.SeasonID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = PO.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = PO.PriceTermID " & _
                " Left Join GenMst GenPay On GenPay.pGenRowID = PO.PaymentID " & _
                " Left Join GenMst GenS On GenS.pGenRowID = PO.ShipmentTerms " & _
                " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = PO.ShipTo " & _
                " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = PO.BillTo " & _
                " Left Join TeamHdr Team On Team.pRowID = PO.TeamID " & _
                " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = PO.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = PO.QRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = PO.QPAID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = PO.LRID " & _
                " Left Join UserMaster um On um.pUserID = PO.recUser " & _
                " Left join GenMst GenColor On GenColor.pGenRowID = Hdr.ColorID and GenColor.GenID = '010'" & _
                " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = PO.POLevelID " & _
                " Left Join GenMst GenPrjName On GenPrjName.pGenRowID = PO.ProjectName " & _
                " Left Join GenMst GenPOCatg On GenPOCatg.pGenRowID = PO.POCatgID " & _
                " Where 1=1 "

            ' -- Associate Check -----------------------------------------------
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " And PO.CustomerID = '" & Trim(CommonFxn.User.ContactID) & "' And (Convert(int, PO.POType) < 50) "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " And PO.VendorID = '" & CommonFxn.User.ContactID & "' And (Convert(int, PO.POType) < 20 Or Convert(int, PO.POType) > 50) "
            End If
            ' ------------------------------------------------------------------

            ' -- Filter for Customer, Vendor & LR - If Selected or Existing Invoice -----------------------
            If Trim(dtInvHdr.Rows(0).Item("LRID")) <> "" Then strQry &= " And PO.LRID = '" & Trim(dtInvHdr.Rows(0).Item("LRID")) & "' "
            If Trim(dtInvHdr.Rows(0).Item("CustomerID")) <> "" Then strQry &= " And PO.CustomerID = '" & Trim(dtInvHdr.Rows(0).Item("CustomerID")) & "' "
            If Trim(dtInvHdr.Rows(0).Item("CompanyID")) <> "" Then strQry &= " And PO.CompanyID = '" & Trim(dtInvHdr.Rows(0).Item("CompanyID")) & "' "
            If Trim(dtInvHdr.Rows(0).Item("VendorID")) <> "" Then strQry &= " And PO.VendorID = '" & Trim(dtInvHdr.Rows(0).Item("VendorID")) & "' "
            If Trim(strInvoiceID) <> "" Then
                If Val(dtInvHdr.Rows(0).Item("POType")) < 20 Then
                    strQry &= " And Convert(int,PO.POType) < 20 "
                Else
                    strQry &= " And Convert(int,PO.POType) = " & Val(dtInvHdr.Rows(0).Item("POType")) & " "
                End If
                If dtInvHdr.Rows(0).Item("IsShipTo") < 1 Or Trim(dtInvHdr.Rows(0).Item("ShipTo")) = "" Then
                    strQry &= " And Hdr.pRowID Not in (Select Hdr2.POItemHdrID From POItemHdrShipToDtl Hdr2 Where Hdr2.POItemHdrID = Hdr.pRowID) "
                End If
            End If
            ' ---------------------------------------------------------------------------------------------

            ' -- PO Item not in This Invoice -----------------------------------
            If Trim(strInvoiceID) <> "" Then
                strQry &= " And Hdr.pRowID not in (Select thisInv.POItemHdrID " & _
                    "               From InvoicePODtl thisInv " & _
                    "               Where thisInv.InvHdrID = '" & Trim(strInvoiceID) & "' " & _
                    "               And thisInv.POItemHdrID = Hdr.pRowID)  "
            End If
            ' ------------------------------------------------------------------

            ' ------------------------------------------------------------------
            If Trim(strProcRange) <> "" Then strQry &= " And Hdr.pRowID in (" & strProcRange & ") "
            If Trim(txtSearch.Value) <> "" Then
                strQry &= " And ( PO.BuyerPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or PO.IIPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or PO.pRowID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or PO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 3), "'", "''") & "%' " & _
                    " Or HdrItm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                    " Or Hdr.CustomerItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or Hdr.CustomerItemRef2 like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or Hdr.VendorItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or Hdr.UPCNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or GenColor.MainDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " ) "
            End If
            ' ------------------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                    strQry &= " And PO." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, PO." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 11, 12, 13, 14, 15, 17, 18
                    If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        strValue = "ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt))"
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        strValue = "ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "Hdr.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "Hdr.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "Hdr.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "Hdr.DeliveryDt"
                    End If
                    strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 30, 31, 32, 33, 56, 51, 52, 53 ' Activity Target/Actual: 30/56 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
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

                    strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
                        "       And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strQry &= " and PO.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(26))
                Case 0                  ' 0 - Open
                    strQry &= " And ( Convert(int,PO.Status) in (0,20) And ISNULL(Hdr.Status,0) in (0,20) ) "

                Case 20                 ' 20 - On Hold
                    strQry &= " And ( (Convert(int,PO.Status) = 20 And ISNULL(Hdr.Status,0) in (0,20) ) Or (Convert(int,PO.Status) in (0,20) And ISNULL(Hdr.Status,0) = 20) ) "

                Case 50                  ' 50 - Cancelled
                    strQry &= " And ((Convert(int,PO.Status) = 50 And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50) "

                Case 65                  ' 65 - Closed
                    strQry &= " And ( (Convert(int,PO.Status) = 65 And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65) "

                Case 41        ' 41 - T & A not made
                    strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
                        "       And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
                        "   ) "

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

                    strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
                        "       And POTnA.ActualDt is null " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case 78        ' 78 - Intial Consolidation not done
                    strQry &= " And Hdr.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "                   Where vslItm.POItemHdrRowID = Hdr.pRowID) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(27)) <> "" Then
                strQry &= " And PO.POLevelID = '" & Trim(arrParamString(27)) & "' "
            End If
            ' -- End - PO Level --------------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strQry &= " And (PO.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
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
                        strQry &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " ) "

                    Case 13             ' 13 - Vendor
                        strQry &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 14             ' 14 - Team
                        strQry &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 21             ' 21 - Item
                        strQry &= " And ( Hdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                            "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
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
                        strQry &= " And ( Hdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case Else           ' ALL
                        strQry &= " And (PO.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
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
                            " Or Hdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                            "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
                            "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "           ) " & _
                            " Or Hdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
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
            strQry &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, PO.POType) < 50 Then ISNULL(PO.CustomerID,'') Else ISNULL(PO.CompanyID,'') End)", Trim(arrParamString(81)))
            strQry &= FrontObject.GetMultiSelectionHelp("PO.BuyerID", Trim(arrParamString(83)))
            strQry &= FrontObject.GetMultiSelectionHelp("PO.DeptID", Trim(arrParamString(84)))
            strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "(Case When Convert(int, PO.POType) < 50 Then ISNULL(PO.CustomerID,'') Else ISNULL(PO.CompanyID,'') End) " & _
                " in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = PO.CustomerID And aAddr.AddrType = '01' ##WHERE## )")

            ' Vendor; Vendor Contact; Vendor Country
            strQry &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, PO.POType) < 20 Or Convert(int, PO.POType) > 50 Then ISNULL(PO.VendorID,'') Else ISNULL(PO.CompanyID,'') End)", Trim(arrParamString(82)))
            strQry &= FrontObject.GetMultiSelectionHelp("PO.MerchID", Trim(arrParamString(86)))
            strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "(Case When Convert(int, PO.POType) < 20 Or Convert(int, PO.POType) > 50 Then ISNULL(PO.VendorID,'') Else ISNULL(PO.CompanyID,'') End) " & _
                " in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = PO.VendorID And aAddr.AddrType = '01' ##WHERE## )")

            ' Product Category
            strQry &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(88)), " Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where POItemDtl.POItemHdrID = Hdr.pRowID  ##WHERE## )")

            ' Product
            strQry &= FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(89)), "Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where POItemDtl.POItemHdrID = Hdr.pRowID ##WHERE## )")

            ' Team; MR; QR; LR; QPA
            strQry &= FrontObject.GetMultiSelectionHelp("PO.TeamID", Trim(arrParamString(90)))
            strQry &= FrontObject.GetMultiSelectionHelp("PO.MRTeam", Trim(arrParamString(91)))
            strQry &= FrontObject.GetMultiSelectionHelp("PO.QRID", Trim(arrParamString(92)))
            strQry &= FrontObject.GetMultiSelectionHelp("PO.LRID", Trim(arrParamString(93)))
            strQry &= FrontObject.GetMultiSelectionHelp("PO.QPAID", Trim(arrParamString(94)))

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            strQry &= FrontObject.GetMultiSelectionHelp("PO.SeasonID", Trim(arrParamString(95)))
            strQry &= FrontObject.GetMultiSelectionHelp("PO.CurrencyID", Trim(arrParamString(96)))
            strQry &= FrontObject.GetMultiSelectionHelp("PO.PriceTermID", Trim(arrParamString(97)))
            strQry &= FrontObject.GetMultiSelectionHelp("PO.PaymentID", Trim(arrParamString(98)))
            strQry &= FrontObject.GetMultiSelectionHelp("PO.ShipmentTerms", Trim(arrParamString(99)))

            ' Ship Via
            strQry &= FrontObject.GetMultiSelectionHelp("Hdr.ShipModeID", Trim(arrParamString(100)))
            strQry &= FrontObject.GetMultiSelectionHelp("Hdr.PortOfLoadingID", Trim(arrParamString(101)))
            strQry &= FrontObject.GetMultiSelectionHelp("Hdr.PortOfDischargeID", Trim(arrParamString(102)))

            ' Project Name
            strQry &= FrontObject.GetMultiSelectionHelp("PO.ProjectName", Trim(arrParamString(103)))
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            ' --- To Load POs having Balance Qty to Ship ----------------
            strQry = " Select tbl.POID, tbl.POTypeID, tbl.PONO, tbl.IIPONo, tbl.ReciptDate, tbl.BuyerPODt, " & _
                " tbl.POLevelDescr, tbl.ProjectNameDescr, tbl.POCategoryDescr, tbl.POColorID, " & _
                " tbl.DeliveryDt, tbl.ConfirmDelDt, tbl.ShipTargetDt, tbl.ExFactory, tbl.ExtendedDt, tbl.InDCDate, tbl.InStoreDate, " & _
                " tbl.NoOfExtension, tbl.LatestDelDt, tbl.ETD, " & _
                " tbl.POStatus, tbl.ItemStatus, tbl.OrderType, tbl.POItemStatus, " & _
                " tbl.SetItemID, tbl.ItemSet,tbl.ItemNo, tbl.POHdrRowID, tbl.CustomerItemRef, " & _
                " tbl.CustomerItemRef2, " & _
                " tbl.CustomerItemDescr, tbl.VendorItemRef, tbl.ColorID, tbl.Color, tbl.OrderQty, tbl.Price, " & _
                " tbl.CustomerID, tbl.Customer, tbl.BuyerName, tbl.Department, tbl.VendorID, tbl.Vendor, tbl.VendorContact, " & _
                " tbl.TeamID, tbl.Team, tbl.TeamCoOrdinator, tbl.MRTeam, tbl.MR, tbl.LRID, tbl.LR, " & _
                " tbl.QRID, tbl.QR, tbl.QPAID, tbl.QPA, tbl.ShipModeDescr, tbl.ShipmentTerm, " & _
                " tbl.PortofLoading, tbl.PortofDischarge, tbl.FinalDestinaton, " & _
                " tbl.CurrDescr, tbl.PayTermDescr, tbl.PriceTermDescr, tbl.SeasonDescr, " & _
                " tbl.ShipToDescr, tbl.BillToDescr, " & _
                " tbl.ShippedTD, tbl.InspectedTD, tbl.AutoApprove " & _
                " From (" & strQry & ") tbl " & _
                " Where tbl.TeamMode > 0 And tbl.OrderQty > tbl.ShippedTD "
            If CommonFxn.GetValidationValue(38) < 2 Then
                strQry &= "And tbl.InspectedTD > tbl.ShippedTD "
                ' strQry &= "AND CustomerId <>'DEL0000001' And tbl.InspectedTD > tbl.ShippedTD "
            End If
            strQry &= " Order By tbl.POID, tbl.POHdrRowID "
            ' --------------------------------------------------------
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
        Public Sub FillGrid()
            Dim intLoop, intI, intPOTypeID As Integer
            Dim strParam, strOneSet, strLastPOID, strPORef, strItemRef, strItemBody, strTooltip, strValue As String
            Dim blnCoordination, blnSales, blnPurchase As Boolean
            Dim dr() As DataRow

            If IsNothing(dtPODtl) Then Exit Sub

            strParam = "" : strLastPOID = ""
            blnCoordination = dtPODtl.Select("POTypeID < 20").Length > 0
            blnSales = dtPODtl.Select("POTypeID > 20 And POTypeID < 50").Length > 0
            blnPurchase = dtPODtl.Select("POTypeID > 50").Length > 0

            Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<TR>")
            Response.Write("<TD colspan='2' valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Select<br />PO<br />No.</TD>")
            Response.Write("<TD colspan='2' valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Customer<br />Reference</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Order<br />Quantity</TD>")
            Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Shipped<br />Till Date</TD>")
            Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Balance<br />To Ship</TD>")

            If (blnCoordination Or blnPurchase) And CommonFxn.GetValidationValue(38) = 0 Then
                Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Inspected<br />Till Date</TD>")
            End If

            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>PO<br />Date</TD>")
            If Trim(dtInvHdr.Rows(0).Item("CustomerID")) = "" Then
                Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>" & IIf(Not blnCoordination And Not blnSales, "Company", "Customer") & "</TD>")
            End If
            If Trim(dtInvHdr.Rows(0).Item("VendorID")) = "" Then
                Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>" & IIf(Not blnCoordination And Not blnPurchase, "Company", "Vendor") & "</TD>")
            End If
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Ship<BR>Via</TD>")
            Response.Write("</TR>")

            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For intLoop = intStartRow To dtPODtl.Rows.Count - 1
                If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                intPOTypeID = dtPODtl.Rows(intLoop).Item("POTypeID")
                strCaptionConfigPrefix = "76~" & IIf(intPOTypeID > 50, "31", "21") & "~"
                If strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") Then
                    strParam = ""
                    dr = dtPODtl.Select("POID = '" & dtPODtl.Rows(intLoop).Item("POID") & "' And POItemStatus = 0")
                    For intI = 0 To dr.Length - 1
                        strParam &= IIf(Trim(strParam) = "", "", "|") & dr(intI).Item("POHdrRowID")
                        If intPOTypeID < 20 And CommonFxn.GetValidationValue(38) = 0 Then                ' Aginst QR
                            strParam &= "~" & Format(System.Math.Min(dr(intI).Item("OrderQty") - dr(intI).Item("ShippedTD"), dr(intI).Item("InspectedTD") - dr(intI).Item("ShippedTD")), "0.####")
                        Else                                                        ' Aginst PO
                            strParam &= "~" & Format(dr(intI).Item("OrderQty") - dr(intI).Item("ShippedTD"), "0.####")
                        End If
                        strParam &= "~" & Format(dr(intI).Item("Price"), "0.####") & "~" & Format(dr(intI).Item("AutoApprove"), "0")
                    Next
                End If

                ' ------ Build PO Ref -----------------------
                strPORef = IIf(Trim(dtPODtl.Rows(intLoop).Item("PONo")) = "", Trim(dtPODtl.Rows(intLoop).Item("IIPONo")), Trim(dtPODtl.Rows(intLoop).Item("PONo")))
                ' -------------------------------------------

                ' ------ Build Item Ref ---------------------
                strItemRef = ""
                If Trim(dtPODtl.Rows(intLoop).Item("CustomerItemRef")) <> "" Then
                    strItemRef &= Trim(dtPODtl.Rows(intLoop).Item("CustomerItemRef"))
                ElseIf Trim(dtPODtl.Rows(intLoop).Item("SetItemID")) = "" Then
                    strItemRef &= Trim(dtPODtl.Rows(intLoop).Item("ItemSet"))
                Else
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItemRef &= Trim(dtPODtl.Rows(intLoop).Item("ItemNo"))
                    Else
                        strItemRef &= FrontObject.removeZeros(dtPODtl.Rows(intLoop).Item("ItemNo"), 2)
                    End If
                End If
                If Trim(dtPODtl.Rows(intLoop).Item("Color")) <> "" Then strItemRef &= " (" & Trim(dtPODtl.Rows(intLoop).Item("Color")) & ")"
                strItemRef = Replace(strItemRef, "'", "&#039;")
                ' -------------------------------------------

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(dtPODtl.Rows(intLoop).Item("PONo")) <> "" Then strItemBody &= "<b>" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")), "'", "&#039;") & " No.:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("PONo")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtPODtl.Rows(intLoop).Item("POTypeID")) > 50, "72~31~31", "72~21~21"))) & ":</b> " & FrontObject.removeZeros(Trim(dtPODtl.Rows(intLoop).Item("IIPONO")), 3) & "<br />"
                strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtPODtl.Rows(intLoop).Item("POID")), 3) & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("ItemNo")), "'", "&#039;")
                Else
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtPODtl.Rows(intLoop).Item("ItemNo")), 2)), "'", "&#039;")
                End If
                If Trim(dtPODtl.Rows(intLoop).Item("Color")) <> "" Then strItemBody &= " (" & Replace(Trim(dtPODtl.Rows(intLoop).Item("Color")), "'", "&#039;") & ")"
                strItemBody &= "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Customer Item Description:</b> " & Replace(Replace(Replace(Trim(dtPODtl.Rows(intLoop).Item("CustomerItemDescr")), "'", "&#039;"), Chr(13), "<br />"), Chr(10), "") & "<br />"
                strItemBody &= "<br />"

                If dtPODtl.Rows(intLoop).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtPODtl.Rows(intLoop).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                If dtPODtl.Rows(intLoop).Item("POColorID") < 2 Then strItemBody &= "PO Color is <b>" & IIf(dtPODtl.Rows(intLoop).Item("POColorID") = 0, "Red", "Yellow") & "</b><br />"
                If Trim(dtPODtl.Rows(intLoop).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("ProjectNameDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("POLevelDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>Category:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("POCategoryDescr")), "'", "&#039;") & "<br />"
                If dtPODtl.Rows(intLoop).Item("POStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>PO is " & IIf(dtPODtl.Rows(intLoop).Item("POStatus") = "65", "Closed", IIf(dtPODtl.Rows(intLoop).Item("POStatus") = "50", "Cancelled", IIf(dtPODtl.Rows(intLoop).Item("POStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
                End If
                If dtPODtl.Rows(intLoop).Item("ItemStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>Item is " & IIf(dtPODtl.Rows(intLoop).Item("ItemStatus") = "65", "Closed", IIf(dtPODtl.Rows(intLoop).Item("ItemStatus") = "50", "Cancelled", IIf(dtPODtl.Rows(intLoop).Item("ItemStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
                End If
                strItemBody &= "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtPODtl.Rows(intLoop).Item("POItemStatus") = 65, "Closed", IIf(dtPODtl.Rows(intLoop).Item("POItemStatus") = 50, "Cancel", IIf(dtPODtl.Rows(intLoop).Item("POItemStatus") = 20, "On Hold", ""))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------


                Response.Write("<tr>")

                ' PO Status Icon

                strValue = IIf(dtPODtl.Rows(intLoop).Item("POStatus") = "65", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue), _
                                   IIf(dtPODtl.Rows(intLoop).Item("POStatus") = "50", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue), _
                                       IIf(dtPODtl.Rows(intLoop).Item("POStatus") = "20", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HandIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue))))
                Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderBottom'>")
                If strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") Then
                    Response.Write("<img src='" & strValue & "' />")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Buyer or Temporary PO No
                Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderRight BorderBottom'>")
                If strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") Then
                    If dtPODtl.Rows(intLoop).Item("POStatus") > 0 Then
                        Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>")
                    ElseIf Trim(strInvoiceID) = "" Then
                        Response.Write("<a class='AncHomePage'  href='javascript:SelectPO(" & Chr(34) & dtPODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Trim(dtPODtl.Rows(intLoop).Item("PONO")) = "", Trim(dtPODtl.Rows(intLoop).Item("IIPONO")), Trim(dtPODtl.Rows(intLoop).Item("PONO"))) & Chr(34) & ", " & Chr(34) & strParam & Chr(34) & ")'>")
                    Else            ' If strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") Then
                        Response.Write("<a class='AncHomePage'  href='javascript:selectme(" & Chr(34) & strParam & Chr(34) & ")'>")
                    End If
                    Response.Write(strPORef & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                strValue = IIf(dtPODtl.Rows(intLoop).Item("ItemStatus") = "65", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue), _
                               IIf(dtPODtl.Rows(intLoop).Item("ItemStatus") = "50", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue), _
                                   IIf(dtPODtl.Rows(intLoop).Item("ItemStatus") = "20", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HandIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue))))
                ' Item Status Icon
                Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderBottom'>")
                Response.Write("<img src='" & strValue & "' />")
                Response.Write("</td>")

                ' Customer Item Ref Or Set No
                strOneSet = dtPODtl.Rows(intLoop).Item("POHdrRowID") _
                    & "~" & System.Math.Min(dtPODtl.Rows(intLoop).Item("OrderQty") - dtPODtl.Rows(intLoop).Item("ShippedTD"), dtPODtl.Rows(intLoop).Item("InspectedTD") - dtPODtl.Rows(intLoop).Item("ShippedTD")) _
                    & "~" & dtPODtl.Rows(intLoop).Item("Price") & "~" & dtPODtl.Rows(intLoop).Item("AutoApprove")
                Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align=left valign=top>")
                If dtPODtl.Rows(intLoop).Item("ItemStatus") > 0 Or Trim(strInvoiceID) = "" Then
                    Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ")'>")
                    'ElseIf Trim(strInvoiceID) = "" Then
                    '    Response.Write("<a class='AncHomePage'  href='javascript:SelectPO(" & Chr(34) & dtPODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Trim(dtPODtl.Rows(intLoop).Item("PONO")) = "", Trim(dtPODtl.Rows(intLoop).Item("IIPONO")), Trim(dtPODtl.Rows(intLoop).Item("PONO"))) & Chr(34) & ", " & Chr(34) & strOneSet & Chr(34) & ")'>")
                Else
                    Response.Write("<a class='AncHomePage' href='javascript:selectme(" & Chr(34) & strOneSet & Chr(34) & ")'>")
                End If
                Response.Write(strItemRef & "</a>&nbsp;</td>")

                ' Order Qty
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Format(dtPODtl.Rows(intLoop).Item("OrderQty"), "##,##0.####") & "&nbsp;</TD>")

                ' Shipped-T-D
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Format(dtPODtl.Rows(intLoop).Item("ShippedTD"), "##,##0.####") & "&nbsp;</TD>")

                ' Balance = Order Qty - Shipped-T-D
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Format(dtPODtl.Rows(intLoop).Item("OrderQty") - dtPODtl.Rows(intLoop).Item("ShippedTD"), "##,##0.####") & "&nbsp;</TD>")


                If (blnCoordination Or blnPurchase) And CommonFxn.GetValidationValue(38) = 0 Then            ' Inspected-T-D
                    Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Format(dtPODtl.Rows(intLoop).Item("InspectedTD"), "##,##0.####") & "&nbsp;</TD>")
                End If

                ' PO Date
                Response.Write("<td align='center' valign=top class='BorderRight BorderBottom questext2'>")
                Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("POID") & Chr(34) & ")'>")
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("BuyerPODt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("BuyerPODt"), intDtFormat, True))
                ElseIf Not IsDBNull(dtPODtl.Rows(intLoop).Item("ReciptDate")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ReciptDate"), intDtFormat, True))
                Else
                    Response.Write("- N A -")
                End If
                Response.Write("</a>&nbsp;</td>")

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("ExtendedDt")) Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>" & FrontObject.ConvertInt2String(dtPODtl.Rows(intLoop).Item("NoOfExtension")) & " Extention:</b> " _
                    & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ExtendedDt"), intDtFormat, True, False) _
                    & "</span><br />"
                End If
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ETD"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ShipTargetDt"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("ConfirmDelDt")) Then
                    strItemBody &= "<span " & IIf(IsDBNull(dtPODtl.Rows(intLoop).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
                End If
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("DeliveryDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("DeliveryDt"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("InDCDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("InDCDate"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("InStoreDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("InStoreDate"), intDtFormat, True, False) & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                If Trim(dtPODtl.Rows(intLoop).Item("MR")) <> "" Then strItemBody &= "<b>M R:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("MR")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("BuyerName")) <> "" Then strItemBody &= "<b>Buyer:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("BuyerName")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("VendorContact")) <> "" Then strItemBody &= "<b>Vendor Contact:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("VendorContact")), "'", "&#039;") & "<br />"
                strItemBody &= "<br />"

                If Trim(dtPODtl.Rows(intLoop).Item("Team")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & ":</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("Team")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("TeamCoOrdinator")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & ":</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("TeamCoOrdinator")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("LR")) <> "" Then strItemBody &= "<b>L R:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("LR")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("QR")) <> "" Then strItemBody &= "<b>Q R:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("QR")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("QPA")) <> "" Then strItemBody &= "<b>Q P A:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("QPA")), "'", "&#039;") & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                If Trim(dtPODtl.Rows(intLoop).Item("ShipModeDescr")) <> "" Then strItemBody &= "<b>Ship Via:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("ShipModeDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("ShipmentTerm")) <> "" Then strItemBody &= "<b>Ship Term:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("ShipmentTerm")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("PortofLoading")) <> "" Then strItemBody &= "<b>Port of Loading:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("PortofLoading")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("PortofDischarge")) <> "" Then strItemBody &= "<b>Port of Discharge:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("PortofDischarge")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("FinalDestinaton")) <> "" Then strItemBody &= "<b>Final Desitinition:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("FinalDestinaton")), "'", "&#039;") & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("ShipToDescr")) <> "" Then strItemBody &= "<b>Ship To:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("ShipToDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("BillToDescr")) <> "" Then strItemBody &= "<b>Bill To:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("BillToDescr")), "'", "&#039;") & "<br />"

                If Trim(dtPODtl.Rows(intLoop).Item("SeasonDescr")) <> "" Then strItemBody &= "<b>Season:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("SeasonDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("PayTermDescr")) <> "" Then strItemBody &= "<b>Payment Terms:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("PayTermDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("PriceTermDescr")) <> "" Then strItemBody &= "<b>Price Terms:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("PriceTermDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("CurrDescr")) <> "" Then strItemBody &= "<b>Currency:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("CurrDescr")), "'", "&#039;") & "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtPODtl.Rows(intLoop).Item("POItemStatus") = 65, "Closed", IIf(dtPODtl.Rows(intLoop).Item("POItemStatus") = 50, "Cancel", IIf(dtPODtl.Rows(intLoop).Item("POItemStatus") = 20, "On Hold", ""))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                If Trim(dtInvHdr.Rows(0).Item("CustomerID")) = "" Then
                    Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align='left' valign=top>")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("CustomerID") & Chr(34) & ")' class='questions'>")
                    Response.Write(Trim(dtPODtl.Rows(intLoop).Item("Customer")))
                    Response.Write("&nbsp;</TD>")
                End If

                If Trim(dtInvHdr.Rows(0).Item("VendorID")) = "" Then
                    Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align='left' valign=top>")
                    If intPOTypeID < 20 Then
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("VendorID") & Chr(34) & ")' class='questext2'>")
                    Else
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("VendorID") & Chr(34) & ")' class='questions'>")
                    End If
                    Response.Write(Trim(dtPODtl.Rows(intLoop).Item("Vendor")))
                    Response.Write("&nbsp;</td>")
                End If

                ' Ex-Factory
                Response.Write("<td " & strTooltip & " align='center' valign=top class='BorderRight BorderBottom questext2'>")
                Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ")'>")
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("ExFactory")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ExFactory"), intDtFormat, True))
                ElseIf Not IsDBNull(dtPODtl.Rows(intLoop).Item("LatestDelDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("LatestDelDt"), intDtFormat, True))
                ElseIf Not IsDBNull(dtPODtl.Rows(intLoop).Item("DeliveryDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("DeliveryDt"), intDtFormat, True))
                Else
                    Response.Write("- N A -")
                End If
                Response.Write("</a>&nbsp;</td>")

                ' Ship Via
                Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align='left' valign='top'>")
                Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ")'>")
                Response.Write(Replace(Trim(dtPODtl.Rows(intLoop).Item("ShipModeDescr")), "'", "&#039;"))
                Response.Write("</a>&nbsp;</TD>")

                Response.Write("</TR>")

                strLastPOID = dtPODtl.Rows(intLoop).Item("POID")
            Next
            Response.Write("<TR><TD colspan='" & (10 + IIf((blnCoordination Or blnPurchase) And CommonFxn.GetValidationValue(38) = 0, 1, 0) + IIf(Trim(dtInvHdr.Rows(0).Item("CustomerID")) = "", 1, 0) + IIf(Trim(dtInvHdr.Rows(0).Item("VendorID")) = "", 1, 0)) & "' class='silver BorderPageBottom'>&nbsp;</TD></TR>")

            Response.Write("</Table>")
        End Sub
        Private Function FillDetailV1(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strValue, strValue1 As String

            ' ------- Inspected-T-D - Only for Coordination Order --------
            If CommonFxn.GetValidationValue(38) = 1 Then                ' Aginst Inspection done in PO TnA
                strValue = " (Case " & _
                    "   When (Select Count(*) From POItemDtl pDtl " & _
                    "           Inner Join POTnA pTnA on pTnA.POItemDtlRowID = pDtl.pRowID " & _
                    "                   And pTnA.ActivityID = 'SYS0000003' And pTnA.ActualDt is not null " & _
                    "           Where pDtl.POItemHdrID = Hdr.pRowID) > 0 " & _
                    "   Then 0 Else Hdr.Qty End) "
            Else            ' If CommonFxn.GetValidationValue(38) = 0 Then                ' Aginst QR
                strValue = " ISNULL((Select MIN(ISNULL(tbl.AcceptedQty,0) / (Case When QRPO.QtySet <= 0 Then 1 Else QRPO.QtySet End)) As AcceptedSetQty " & _
                    " 	    From POItemDtl QRPO " & _
                    " 	    Left Join (Select QRP.POItemDtlRowID, Sum(QRP.AcceptedQty) As AcceptedQty From QRPOItemDtl QRP " & _
                    " 		        Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID " & _
                    "                           And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45', '50') " & _
                    " 		        Group by QRP.POItemDtlRowID) tbl On tbl.POItemDtlRowID = QRPO.pRowID " & _
                    " 	    Where QRPO.POItemHdrID = Hdr.pRowID),0) "
            End If
            ' ------------------------------------------------------------

            ' ------------Load PO Item details----------------------------
            strQry = " Select ISNULL(PO.pRowID,'') As POID, Convert(int, ISNULL(PO.POType,'')) As POTypeID, " & _
            " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
            " ISNULL(PO.IIPONo,'') As IIPONo, PO.ReciptDate, PO.BuyerPODt, ISNULL(gdPOLevel.MainDescr,'') As POLevelDescr, PO.ColorID as POColorID," & _
            " Hdr.DeliveryDt, Hdr.ConfirmDelDt, ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt) As ShipTargetDt, " & _
            " Hdr.ExFactory, Hdr.ExtendedDt, Hdr.InDCDate, Hdr.InStoreDate, " & _
            " ISNULL((Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
            "                   Where DlyExtn.POItemHdrID = Hdr.pRowID),0) As NoOfExtension, " & _
            " ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt) As LatestDelDt, " & _
            " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)) As ETD, " & _
            " PO.Status as POStatus, Hdr.Status as ItemStatus, PO.OrderType, " & _
            " POItemStatus = (Case When Hdr.Status > 0 Then Hdr.Status Else Convert(int,PO.status) End), " & _
            " " & _
            " ISNULL(Hdr.ItemID,'') As SetItemID, Hdr.ItemSet, ISNULL(HdrItm.ItemNo,'') As ItemNo, " & _
            " ISNULL(Hdr.pRowID,'') as POHdrRowID, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, " & _
            " ISNULL(Hdr.CustomerItemRef2,'') As CustomerItemRef2, " & _
            " ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
            " ISNULL(Hdr.ColorID,'') as ColorID, ISNULL(GenColor.MainDescr,'') as Color, " & _
            " ISNULL(Hdr.Qty,0) As OrderQty, ISNULL(Hdr.Price,0) As Price, " & _
            " " & _
            " ISNULL(PO.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') As Customer, " & _
            " ISNULL(AssoBuy.DisplayName,'') As BuyerName, ISNULL(Dept.MainDescr,'') as Department, " & _
            " ISNULL(PO.VendorID,'') As VendorID, ISNULL(Ven.DisplayName,'') As Vendor, ISNULL(Mer.DisplayName,'') As VendorContact, " & _
            " ISNULL(PO.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') As CompanyName, " & _
            " " & _
            " ISNULL(PO.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') as Team, ISNULL(teamCo.UserName,'') As TeamCoOrdinator, " & _
            " ISNULL(PO.MRTeam,'') As MRTeam, ISNULL(umMR.UserName,'') as MR, " & _
            " ISNULL(PO.LRID,'') As LRID, ISNULL(umLR.UserName,'') as LR, " & _
            " ISNULL(PO.QRID,'') As QRID, ISNULL(umQR.UserName,'') as QR, " & _
            " ISNULL(PO.QPAID,'') As QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
            " ISNULL(gdShip.MainDescr,'') As ShipModeDescr, ISNULL(GenS.MainDescr,'') As ShipmentTerm, " & _
            " ISNULL(gdLoad.MainDescr, '') PortofLoading, ISNULL(gdDisc.MainDescr, '') PortofDischarge, " & _
            " ISNULL(Hdr.Destination,'') As FinalDestinaton, " & _
            " CurrDescr = (Case When ISNULL(GenC.Abbrv,'') = '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
            " ISNULL(GenPay.MainDescr,'') As PayTermDescr, ISNULL(GenP.MainDescr,'') As PriceTermDescr, ISNULL(GenSea.MainDescr,'') As SeasonDescr, " & _
            " ISNULL(AssoAddShip.DisplayName,'') as ShipToDescr, ISNULL(AssoAddBill.DisplayName,'') as BillToDescr, " & _
            " " & _
            " ISNULL((Select Sum(AnyInvItem.ShippedQty) " & _
            " 	    From InvoicePODtl AnyInvItem " & _
            " 	    Inner Join InvoiceHdr AnyInvHdr on AnyInvHdr.pRowID = AnyInvItem.InvHdrID " & _
            "         	    And AnyInvHdr.Status in ('00', '20') " & _
            " 	    Where AnyInvItem.POItemHdrID = Hdr.pRowID),0) As ShippedTD, " & _
            " " & _
            " InspectedTD = (Case When Convert(int, PO.POType) > 20 Or " & Val(CommonFxn.GetValidationValue(38)) & " > 1 " & _
            "                       Then Hdr.Qty Else " & strValue & " End), " & _
            " " & _
            " umMR.AutoApprove " & _
            " From POHdr PO " & _
            " Inner Join POItemHdr Hdr on Hdr.POID = PO.pRowID " & _
            " Left Join ItemMst HdrItm On HdrItm.pRowID = Hdr.ItemID " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = PO.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = PO.VendorID " & _
            " Left Join AssoHeader Co On Co.pRowID = PO.CompanyID " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = PO.BuyerID " & _
            " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = PO.DeptID " & _
            " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
            " Left Join AssoContact Mer On Mer.pRowID = PO.MerchID " & _
            " Left Join GenMst gdShip on gdShip.GenID = '175' And gdShip.pGenRowID = Hdr.ShipModeID " & _
            " Left join GenMst gdLoad On gdLoad.pGenRowID = Hdr.PortofLoadingID " & _
            " Left join GenMst gdDisc On gdDisc.pGenRowID = Hdr.PortofDischargeID " & _
            " Left Join GenMst GenSea On GenSea.pGenRowID = PO.SeasonID " & _
            " Left Join GenMst GenC On GenC.pGenRowID = PO.CurrencyID " & _
            " Left Join GenMst GenP On GenP.pGenRowID = PO.PriceTermID " & _
            " Left Join GenMst GenPay On GenPay.pGenRowID = PO.PaymentID " & _
            " Left Join GenMst GenS On GenS.pGenRowID = PO.ShipmentTerms " & _
            " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = PO.ShipTo " & _
            " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = PO.BillTo " & _
            " Left Join TeamHdr Team On Team.pRowID = PO.TeamID " & _
            " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
            " Left Join SubTeamHeader umMR on umMR.pRowID = PO.MRTeam " & _
            " Left Join SubTeamHeader umQR on umQR.pRowID = PO.QRID " & _
            " Left Join SubTeamHeader umQPA on umQPA.pRowID = PO.QPAID " & _
            " Left Join SubTeamHeader umLR on umLR.pRowID = PO.LRID " & _
            " Left Join UserMaster um On um.pUserID = PO.recUser " & _
            " Left join GenMst GenColor On GenColor.pGenRowID = Hdr.ColorID and GenColor.GenID = '010'" & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = PO.POLevelID " & _
            " Where 1=1 "

            ' -- PO Types ------------------------------------------------------
            strQry &= " And Convert(int, PO.POType) < 50 "
            If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
                strQry &= " And Convert(int, PO.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
            End If
            ' ------------------------------------------------------------------

            ' -- Filter for Customer, Vendor & LR - If Selected or Existing Invoice -----------------------
            If Trim(dtInvHdr.Rows(0).Item("LRID")) <> "" Then strQry &= " And PO.LRID = '" & Trim(dtInvHdr.Rows(0).Item("LRID")) & "' "
            If Trim(dtInvHdr.Rows(0).Item("CustomerID")) <> "" Then strQry &= " And PO.CustomerID = '" & Trim(dtInvHdr.Rows(0).Item("CustomerID")) & "' "
            If Trim(dtInvHdr.Rows(0).Item("CompanyID")) <> "" Then strQry &= " And PO.CompanyID = '" & Trim(dtInvHdr.Rows(0).Item("CompanyID")) & "' "
            If Trim(dtInvHdr.Rows(0).Item("VendorID")) <> "" Then
                strQry &= " And PO.VendorID = '" & Trim(dtInvHdr.Rows(0).Item("VendorID")) & "' "
                If Val(dtInvHdr.Rows(0).Item("POType")) < 20 Then
                    strQry &= " And Convert(int,PO.POType) < 20 "
                Else
                    strQry &= " And Convert(int,PO.POType) = " & Val(dtInvHdr.Rows(0).Item("POType")) & " "
                End If
            End If
            ' ---------------------------------------------------------------------------------------------

            ' -- PO Item not in This Invoice -----------------------------------
            If Trim(strInvoiceID) <> "" Then
                strQry &= " And Hdr.pRowID not in (Select thisInv.POItemHdrID " & _
                    "               From InvoicePODtl thisInv " & _
                    "               Where thisInv.InvHdrID = '" & Trim(strInvoiceID) & "' " & _
                    "               And thisInv.POItemHdrID = Hdr.pRowID)  "
            End If
            ' ------------------------------------------------------------------

            ' ------------------------------------------------------------------
            If Trim(strProcRange) <> "" Then strQry &= " And Hdr.pRowID in (" & strProcRange & ") "
            If Trim(txtSearch.Value) <> "" Then
                strQry &= " And ( PO.BuyerPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or PO.IIPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or PO.pRowID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or PO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 3), "'", "''") & "%' " & _
                    " Or HdrItm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                    " Or Hdr.CustomerItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or Hdr.CustomerItemRef2 like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or Hdr.VendorItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or Hdr.UPCNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or GenColor.MainDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " ) "
            End If
            ' ------------------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                    strQry &= " And PO." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, PO." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 11, 12, 13, 14, 15, 17, 18
                    If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        strValue = "ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt))"
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        strValue = "ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "Hdr.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "Hdr.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "Hdr.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "Hdr.DeliveryDt"
                    End If
                    strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 30, 31, 32, 33, 56, 51, 52, 53 ' Activity Target/Actual: 30/56 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                    strValue = IIf(Val(arrParamString(24)) < 50, "EstimatedDt", "ActualDt")
                    If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                    ElseIf InStr("--32--53--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                    ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                    Else
                        strValue1 = ""
                    End If

                    strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
                        "       And POTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, POTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strQry &= " and PO.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(26))
                Case 0                  ' 0 - Open
                    strQry &= " And ( Convert(int,PO.Status) in (0,20) And ISNULL(Hdr.Status,0) in (0,20) ) "

                Case 20                 ' 20 - On Hold
                    strQry &= " And ( (Convert(int,PO.Status) = 20 And ISNULL(Hdr.Status,0) in (0,20) ) Or (Convert(int,PO.Status) in (0,20) And ISNULL(Hdr.Status,0) = 20) ) "

                Case 50                  ' 50 - Cancelled
                    strQry &= " And ((Convert(int,PO.Status) = 50 And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50) "

                Case 65                  ' 65 - Closed
                    strQry &= " And ( (Convert(int,PO.Status) = 65 And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65) "

                Case 41        ' 41 - T & A not made
                    strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
                        "       And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
                        "   ) "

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

                    strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
                        "       And POTnA.ActualDt is null " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case 78        ' 78 - Intial Consolidation not done
                    strQry &= " And Hdr.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "                   Where vslItm.POItemHdrRowID = Hdr.pRowID) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(27)) <> "" Then
                strQry &= " And PO.POLevelID = '" & Trim(arrParamString(27)) & "' "
            End If
            ' -- End - PO Level --------------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strQry &= " And (PO.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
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
                        strQry &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " ) "

                    Case 13             ' 13 - Vendor
                        strQry &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 14             ' 14 - Team
                        strQry &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 21             ' 21 - Item
                        strQry &= " And ( Hdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                            "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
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
                        strQry &= " And ( Hdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case Else           ' ALL
                        strQry &= " And (PO.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or PO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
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
                            " Or Hdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                            "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
                            "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "           ) " & _
                            " Or Hdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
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
            If Trim(arrParamString(81)) <> "" Then strQry &= " And PO.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            If Trim(arrParamString(83)) <> "" Then strQry &= " And PO.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            If Trim(arrParamString(84)) <> "" Then strQry &= " And PO.DeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            If Trim(arrParamString(85)) <> "" Then strQry &= " And PO.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = PO.CustomerID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

            ' Vendor; Vendor Contact; Vendor Country
            If Trim(arrParamString(82)) <> "" Then strQry &= " And (Case When Convert(int, PO.POType) < 20 Then ISNULL(PO.VendorID,'') Else ISNULL(PO.CompanyID,'') End) " & _
                " " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            If Trim(arrParamString(86)) <> "" Then strQry &= " And PO.MerchID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
            If Trim(arrParamString(87)) <> "" Then strQry &= " And (Case When Convert(int, PO.POType) < 20 Then ISNULL(PO.VendorID,'') Else ISNULL(PO.CompanyID,'') End) " & _
                " in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = PO.VendorID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & " ) "

            ' Product Category
            If Trim(arrParamString(88)) <> "" Then strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
                "   And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & " ) "

            ' Product
            If Trim(arrParamString(89)) <> "" Then strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
                "   And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ") ") & " ) "

            ' Team; MR; QR; LR; QPA
            If Trim(arrParamString(90)) <> "" Then strQry &= " And PO.TeamID  " & IIf(InStr(Trim(LCase(arrParamString(90))), "null") > 0, " is null ", "in(" & Trim(arrParamString(90)) & ")")
            If Trim(arrParamString(91)) <> "" Then strQry &= " And PO.MRTeam " & IIf(InStr(Trim(LCase(arrParamString(91))), "null") > 0, " is null ", "in(" & Trim(arrParamString(91)) & ")")
            If Trim(arrParamString(92)) <> "" Then strQry &= " And PO.QRID " & IIf(InStr(Trim(LCase(arrParamString(92))), "null") > 0, " is null ", "in(" & Trim(arrParamString(92)) & ")")
            If Trim(arrParamString(93)) <> "" Then strQry &= " And PO.LRID " & IIf(InStr(Trim(LCase(arrParamString(93))), "null") > 0, " is null ", "in(" & Trim(arrParamString(93)) & ")")
            If Trim(arrParamString(94)) <> "" Then strQry &= " And PO.QPAID " & IIf(InStr(Trim(LCase(arrParamString(94))), "null") > 0, " is null ", "in(" & Trim(arrParamString(94)) & ")")

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            If Trim(arrParamString(95)) <> "" Then strQry &= " And PO.SeasonID  " & IIf(InStr(Trim(LCase(arrParamString(95))), "null") > 0, " is null ", "in(" & Trim(arrParamString(95)) & ")")
            If Trim(arrParamString(96)) <> "" Then strQry &= " And PO.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(96))), "null") > 0, " is null ", "in(" & Trim(arrParamString(96)) & ")")
            If Trim(arrParamString(97)) <> "" Then strQry &= " And PO.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(97))), "null") > 0, " is null ", "in(" & Trim(arrParamString(97)) & ")")
            If Trim(arrParamString(98)) <> "" Then strQry &= " And PO.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(98))), "null") > 0, " is null ", "in(" & Trim(arrParamString(98)) & ")")
            If Trim(arrParamString(99)) <> "" Then strQry &= " And PO.ShipmentTerms " & IIf(InStr(Trim(LCase(arrParamString(99))), "null") > 0, " is null ", "in(" & Trim(arrParamString(99)) & ")")

            ' Ship Via
            If Trim(arrParamString(100)) <> "" Then strQry &= " And Hdr.ShipModeID  " & IIf(InStr(Trim(LCase(arrParamString(100))), "null") > 0, " is null ", "in(" & Trim(arrParamString(100)) & ")")
            If Trim(arrParamString(101)) <> "" Then strQry &= " And Hdr.PortOfLoadingID  " & IIf(InStr(Trim(LCase(arrParamString(101))), "null") > 0, " is null ", "in(" & Trim(arrParamString(101)) & ")")
            If Trim(arrParamString(102)) <> "" Then strQry &= " And Hdr.PortOfDischargeID  " & IIf(InStr(Trim(LCase(arrParamString(102))), "null") > 0, " is null ", "in(" & Trim(arrParamString(102)) & ")")
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            ' --- To Load POs having Balance Qty to Ship ----------------
            strQry = " Select tbl.POID, tbl.POTypeID, tbl.PONO, tbl.IIPONo, tbl.ReciptDate, tbl.BuyerPODt, tbl.POLevelDescr,tbl.POColorID, " & _
                " tbl.DeliveryDt, tbl.ConfirmDelDt, tbl.ShipTargetDt, tbl.ExFactory, tbl.ExtendedDt, tbl.InDCDate, tbl.InStoreDate, " & _
                " tbl.NoOfExtension, tbl.LatestDelDt, tbl.ETD, " & _
                " tbl.POStatus, tbl.ItemStatus, tbl.OrderType, tbl.POItemStatus, " & _
                " tbl.SetItemID, tbl.ItemSet,tbl.ItemNo, tbl.POHdrRowID, tbl.CustomerItemRef, " & _
                " tbl.CustomerItemRef2, " & _
                " tbl.CustomerItemDescr, tbl.VendorItemRef, tbl.ColorID, tbl.Color, tbl.OrderQty, tbl.Price, " & _
                " tbl.CustomerID, tbl.Customer, tbl.BuyerName, tbl.Department, tbl.VendorID, tbl.Vendor, tbl.VendorContact, " & _
                " tbl.TeamID, tbl.Team, tbl.TeamCoOrdinator, tbl.MRTeam, tbl.MR, tbl.LRID, tbl.LR, " & _
                " tbl.QRID, tbl.QR, tbl.QPAID, tbl.QPA, tbl.ShipModeDescr, tbl.ShipmentTerm, " & _
                " tbl.PortofLoading, tbl.PortofDischarge, tbl.FinalDestinaton, " & _
                " tbl.CurrDescr, tbl.PayTermDescr, tbl.PriceTermDescr, tbl.SeasonDescr, " & _
                " tbl.ShipToDescr, tbl.BillToDescr, " & _
                " tbl.ShippedTD, tbl.InspectedTD, tbl.AutoApprove " & _
                " From (" & strQry & ") tbl " & _
                " Where tbl.OrderQty > tbl.ShippedTD "
            If CommonFxn.GetValidationValue(38) < 2 Then
                strQry &= "And tbl.InspectedTD > tbl.ShippedTD "
            End If
            strQry &= " Order By tbl.POID "
            ' --------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            FillDetailV1 = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Function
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
            sbScript.Append(" InitJS('INVOICEPOHELP', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
