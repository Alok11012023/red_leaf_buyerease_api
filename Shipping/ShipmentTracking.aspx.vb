Namespace BuyerEaseBH

    Partial Class ShipmentTracking
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public ds As DataSet
        Public dtHdr, dtStage, dtContainer, dtModLog, dtCustomer As DataTable
        Public dr() As DataRow

        Public strOptionID, strpRowID, strRemoveStatus, strQry, strStageCombo, strContainerCombo, arrParamString() As String
        Public strAuditLog, strValue, sValue, strParamString, strParamText, DraftMailID As String
        Public intDtFormat, intMode, intCloseMe, intTotalPages, intSelectedPage, intPageSize, intLoadUserSelection As Integer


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
            Ajax.Utility.RegisterTypeForAjax(GetType(ShipmentTracking))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))

            strParamString = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strParamText = FrontObject.FixURL(Trim(Request("ParamText")))
            If Not Page.IsPostBack Then txtSearch.Value = FrontObject.FixURL(Trim(Request("QuickSearchValue")))
            intLoadUserSelection = Val(Request("LoadUserSelection"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If CommonFxn.User.ContactType > 0 Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                Exit Sub
            End If

             ' -- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("ShipmentTrack", strParamText)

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

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))

            If intPageSize < 1 Then intPageSize = 300

            If Not IsPostBack Then
                LoadAllCustomers()
            End If

            LoadDataTables()
            ErrorCode2Msg()
            Me.Title = "Shipment Tracking"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            ' Load Header Info
            strQry = " Select Dense_Rank() OVER( Order By st.PlanningNo, st.SrNo) As RowNumber, st.pRowID, st.SrNo, st.CustomerID, cust.DisplayName As Customer, " & _
                " ISNULL(st.VendorID,'') As VendorID, ven.DisplayName As Vendor, st.InvoiceNo, ISNULL(Inv.vGoodsValue,0) As vGoodsValue, " & _
                " ISNULL(NULLIF(st.InvoiceID,''),Inv.pRowID) As InvoiceID, ISNULL(st.PlanningNo, '') As PlanningNo, " & _
                " ISNULL(st.InvoiceAmt,0) As InvoiceAmt, Replace(Convert(varchar(11), st.DocumentRecDt,106),' ', '-') As DocumentRecDt, " & _
                " Replace(Convert(varchar(11), st.ExFactoryDt,106),' ', '-') As ExFactoryDt, Replace(Convert(varchar(11), st.CargoRecDt,106),' ', '-') As CargoRecDt, " & _
                " Replace(Convert(varchar(11), st.StuffingDt,106),' ', '-') As StuffingDt, st.PortOfLoadingID, ISNULL(gdPort.MainDescr,'') As PortOfLoading, " & _
                " Replace(Convert(varchar(11), st.ActualETD,106),' ', '-') As ActualETD, ISNULL(st.IsActualETD,0) As IsActualETD, st.BLNo, st.AWBNo, st.VesselName, " & _
                " Replace(Convert(varchar(11), st.ActualETA,106),' ', '-') As ActualETA, ISNULL(st.IsActualETA,0) As IsActualETA, st.BillingDt, st.DocSentToCustomer, " & _
                " Replace(Convert(varchar(11), st.VendorPaymentRecDt,106),' ', '-') As VendorPaymentRecDt, st.DocCourierNo, " & _
                " st.CourierCompanyName, st.StageID, st.IsProcessed, ISNULL(st.Remarks,'') As Remarks, ISNULL(st.SampleNo,'') As SampleNo, " & _
                " " & _
                " stp.pRowID As STP_pRwoID, stp.ShipmentTrackingID, stp.InvoicePackID, ISNULL(stp.CBM, 0.0) As CBM, ISNULL(stp.CartonCount,0) As CartonCount, stp.ContainerTypeID, stp.ContainerNo, " & _
                " " & _
                " Replace(Convert(varchar(11), (Select Max(QRHdr.InspectionDt) From QRFeedBackHdr QRHdr Inner Join QRPOItemDtl dtl on dtl.QRHdrID = QRHdr.pRowID " & _
                "   Inner Join POItemDtl PODtl on PODtl.pRowID = dtl.POItemDtlRowID Inner Join POItemHdr POIH on POIH.pRowID = PODtl.POItemHdrID " & _
                "   Inner Join InvoicePODtl iDtl on iDtl.POItemHdrID = POIH.pRowID Where iDtl.InvHdrID = Inv.pRowID And QRHdr.ActivityID = 'SYS0000003' " & _
                " ),106),' ', '-') As InspDate, " & _
                " " & _
                " ISNULL(Stuff((Select Distinct ',' + ISNULL(POHdr.BuyerPONo, POHdr.IIPONO) From POHdr Inner Join POItemHdr POIH on POIH.POID = POHdr.pRowID " & _
                "   Inner Join InvoicePODtl iDtl on iDtl.POItemHdrID = POIH.pRowID Where iDtl.InvHdrID = Inv.pRowID " & _
                "       And ISNULL(POHdr.BuyerPONo, POHdr.IIPONO) not in (Select Data From dbo.split(st.PONO,',')) for xml Path('')), 1, 1, ''),'') + Case When ISNULL(st.PONO,'') <> '' Then ',' Else '' End + ISNULL(st.PONO,'') As PONo" & _
                " " & _
                " From ShipmentTracking st " & _
                " Left Join AssoHeader cust on cust.pRowID = st.CustomerID " & _
                " Left Join AssoHeader ven on ven.pRowID = st.VendorID " & _
                " Left Join GenMst gdPort on gdPort.pGenRowID = st.PortOfLoadingID " & _
                " Left Join InvoiceHdr Inv " & _
                "       on Inv.pRowID = ISNULL(NULLIF(st.InvoiceID,''), (Select Top 1 pRowID From InvoiceHdr iHdr Where iHdr.CustomerID = cust.pRowID And iHdr.VendorID = ven.pRowID " & _
                "       And iHdr.InvNo = st.InvoiceNo And iHdr.AWBNo is null Order by InvDt desc)) " & _
                " Left Join ShipmentTracking_Packing stp on stp.ShipmentTrackingID = st.pRowID " & _
                " Where 1=1 " & _
                " And st.CustomerID " & IIf(ddlCustomer.SelectedValue = "[Not Selected]", " IS NULL ", " = '" & ddlCustomer.SelectedValue & "'") & " "

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Then
                strValue = Trim(txtSearch.Value)
                strQry &= " And (st.InvoiceNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or ISNULL(st.SrNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or ISNULL(st.PONo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or cust.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or ven.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            ' -- End - Quick Search ----------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 3, 4, 98, 99             ' 1 - Invoice Date; 2 - Good Receiving Date; 3 - Document Receiving; 4 - Ex-factory Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "st.recAddDt", IIf(Val(arrParamString(24)) = 98, "st.recDt", IIf(Val(arrParamString(24)) = 4, "st.ExFactoryDt", IIf(Val(arrParamString(24)) = 3, "st.DocumentRecDt", IIf(Val(arrParamString(24)) = 2, "CargoRecDt", "Inv.InvDt")))))
                    strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 21, 22, 23, 24, 25             ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In-store; 25 - AWB/BL Date
                    strValue = IIf(Val(arrParamString(24)) = 25, "st.ActualETD", IIf(Val(arrParamString(24)) = 24, "st.ActualETA", IIf(Val(arrParamString(24)) = 23, "st.ActualETD", IIf(Val(arrParamString(24)) = 22, "st.ActualETA", "st.ActualETD"))))
                    strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "


                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Stage -----------------------------------------------
            If (arrParamString(28) <> "") Then
                strQry &= " And st.StageID = '" & Trim(arrParamString(28)) & "' "
            End If

            ' --------------------------------------------------------

            ' -- Status ----------------------------------------------
            Select Case Val(arrParamString(27))
                Case 0         ' Open (Not sailed out)
                    strQry &= " And ((Inv.Status in ('00','20') And Inv.AWBNo is null) Or ISNULL(st.InvoiceID,'') = '') And st.IsProcessed = 0 "
                Case 1         ' Open (Not sailed out)
                    strQry &= " And (Inv.Status in ('00','20') And Inv.AWBNo is null) And st.IsProcessed = 0"
                Case 2        ' Not Available in system
                    strQry &= " And st.InvoiceID is null And st.IsProcessed = 0"
                Case 3        ' Sailed Out
                    strQry &= " And Inv.AWBNo is not null "
                Case 4        ' Closed
                    strQry &= " And st.IsProcessed = 1 And st.InvoiceID IS NULL "
                Case Else        'All
                    ' DO Nothing
            End Select
            ' -- End - Status ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            If Trim(arrParamString(81)) <> "" Then strQry &= " And (Case When Convert(int, Inv.POType) < 50 Then ISNULL(Inv.CustomerID,'') Else ISNULL(Inv.CompanyID,'') End) " & _
                " " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            If Trim(arrParamString(82)) <> "" Then strQry &= " And (Case When Convert(int, Inv.POType) < 20 Or Convert(int, Inv.POType) > 50 Then ISNULL(Inv.VendorID,'') Else ISNULL(Inv.CompanyID,'') End) " & _
                " " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            If Trim(arrParamString(83)) <> "" Then strQry &= " And st.PortofLoadingID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            If Trim(arrParamString(84)) <> "" Then strQry &= " And Inv.PortofDischarge " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            If Trim(arrParamString(85)) <> "" Then strQry &= " And Inv.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ")")
            If Trim(arrParamString(86)) <> "" Then strQry &= " And Inv.ShipVia " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
            ' -- End - Selection Criteria ----------------------------


            strQry = " WITH ROW_TABLE AS (" & strQry & ") " & _
              "   SELECT *, (SELECT Max(RowNumber) FROM ROW_TABLE) As TotalRecords " & _
              "   FROM ROW_TABLE " & _
              "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
              "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
              "   ORDER BY RowNumber "

            ' Load Stage Master
            strQry &= "Select MainDescr, pGenRowID From GenMst Where GenID = '610' Order by numVal1 "

            ' Load Container Master
            strQry &= "Select MainDescr, pGenRowID From GenMst Where GenID = '325' Order by MainDescr "


            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            dtStage = ds.Tables(1)
            dtContainer = ds.Tables(2)


            ' ----- Build Stage Combo String ------------------------
            strStageCombo = ""
            Dim sb As StringBuilder = New StringBuilder()
            For intLoop = 0 To dtStage.Rows.Count - 1
                sb.Append(IIf(sb.Length = 0, "", "|"))
                sb.Append(Trim(dtStage.Rows(intLoop).Item("MainDescr"))) : sb.Append("~") : sb.Append(Trim(dtStage.Rows(intLoop).Item("pGenRowID")))
            Next
            strStageCombo = sb.ToString()

            ' ----- Build Container Combo String --------------------
            strContainerCombo = ""
            sb = New StringBuilder()
            For intLoop = 0 To dtContainer.Rows.Count - 1
                sb.Append(IIf(sb.Length = 0, "", "|"))
                sb.Append(Trim(dtContainer.Rows(intLoop).Item("MainDescr"))) : sb.Append("~") : sb.Append(Trim(dtContainer.Rows(intLoop).Item("pGenRowID")))
            Next
            strContainerCombo = sb.ToString()


            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If ds.Tables(0).Rows.Count > 0 Then intTotalPages = Val(ds.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            '---------------------------------------------------------------------

            Return True
        End Function

        Private Sub LoadAllCustomers()
            Dim strQry As String
            strQry = "Select cust.pRowID, cust.Name" & _
                " From AssoHeader cust " & _
                " Where cust.recEnable = 1 And cust.AssociateTypeID = '01'" & _
                " And Exists(Select * From POHdr Where CustomerID = cust.pRowID And POHdr.Status in (0,20,70)) " & _
                " Order by Name "

            ds = CommonFxn.GetData(strQry)

            If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 Then
                dtCustomer = ds.Tables(0)

                ddlCustomer.DataTextField = "Name"
                ddlCustomer.DataValueField = "pRowID"
                ddlCustomer.DataSource = dtCustomer
                ddlCustomer.DataBind()
                ddlCustomer.Items.Insert(0, "[Not Selected]")
            End If
        End Sub
#End Region

#Region " Ajax Method "
        <System.Web.Services.WebMethod()> _
        Public Shared Function GetInvoiceList(ByVal CustomerID As String, ByVal VendorID As String, ByVal Prefix As String) As String()
            Dim Vendor As New System.Collections.Generic.List(Of String)()

            Dim strQry As String
            strQry = ""
            strQry = "Select iHdr.pRowID, iHdr.InvNo As DisplayName, iHdr.vGoodsValue, Replace(Convert(varchar(11), iHdr.DcoumentRecDt,106),' ', '-') As DcoumentRecDt, " & _
                " Replace(Convert(varchar(11), iHdr.ExFactoryDt,106),' ', '-') As ExFactoryDt, iHdr.PortOfLoading, ISNULL(gdPort.MainDescr,'') As PortOfLoadingDescr, " & _
                " Stuff((Select Distinct ', ' + ISNULL(NULLIF(BuyerPONo,''),IIPONo) From POHdr Inner Join POItemHdr POIH on POIH.POID = POHdr.pRowID " & _
                "           Inner Join InvoicePODtl iDtl ON iDtl.POItemHdrID = POIH.pRowID Where iDtl.InvHdrID = iHdr.pRowID And POHdr.Status <> '50' " & _
                "           And POIH.Status <> '50' for xml path('')), 1, 2, '') As PONO, " & _
                " Stuff((Select '^ ' + iPack.pRowID + '~' + Convert(varchar(10),iPack.CBMPerCarton) + '~' + Convert(varchar(4),iPack.NoOfCarton) " & _
                "       From InvoicePack iPack Where iPack.InvHdrID = iHdr.pRowID for XML Path('')), 1, 2, '') As InvoicePack, " & _
                " Replace(Convert(varchar(11), (Select Max(QRHdr.InspectionDt) From QRFeedBackHdr QRHdr Inner Join QRPOItemDtl dtl on dtl.QRHdrID = QRHdr.pRowID " & _
                "   Inner Join POItemDtl PODtl on PODtl.pRowID = dtl.POItemDtlRowID Inner Join POItemHdr POIH on POIH.pRowID = PODtl.POItemHdrID " & _
                "   Inner Join InvoicePODtl iDtl on iDtl.POItemHdrID = POIH.pRowID Where iDtl.InvHdrID = iHdr.pRowID And QRHdr.ActivityID = 'SYS0000003' " & _
                " ),106),' ', '-') As InspDate " & _
                " From InvoiceHdr iHdr " & _
                " Left Join AssoHeader cust on cust.pRowID = iHdr.CustomerID " & _
                " Left Join AssoHeader ven on ven.pRowID = iHdr.VendorID " & _
                " Left Join GenMst gdPort on gdPort.pGenRowID = iHdr.PortOfLoading " & _
                " Where Convert(int,iHdr.Status) in (0, 20) " & IIf(Trim(CustomerID) <> "", "And cust.pRowID = '" & Trim(CustomerID) & "'", "") & IIf(Trim(VendorID) <> "", " And ven.pRowID = '" & Trim(VendorID) & "' ", "") & _
                "   And iHdr.InvNo like '" & Prefix & "%' " & _
                "   And Not Exists(Select * From ShipmentTracking st Where st.InvoiceID = iHdr.pRowID) And iHdr.AWBNo is Null"

            Dim CommonFxn = HttpContext.Current.Session("CommonFxn")
            Dim ds As DataSet = CommonFxn.GetData(strQry)
            For Each datarow As DataRow In ds.Tables(0).Rows
                Vendor.Add(String.Format("{0}|{1}|{2}|{3}|{4}|{5}|{6}|{7}|{8}|{9}", datarow("DisplayName"), datarow("pRowID"), datarow("PONo"), datarow("vGoodsValue"), datarow("DcoumentRecDt"), datarow("ExFactoryDt"), datarow("PortOfLoadingDescr"), datarow("InvoicePack"), datarow("InspDate"), datarow("PortOfLoading")))
            Next
            Return Vendor.ToArray()
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim sVal, arr(), arrVal(), strPRowID As String

            ErrorCode2Msg("")

            sVal = Request("hdSaveString")
            If sVal = "" Then Exit Sub

            arr = Split(sVal, "|")
            If arr.Length < 1 Then Exit Sub

            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then
                ErrorCode2Msg("DB Connectivity Failed.")
                Exit Sub
            End If

            For i = 0 To arr.Length - 1
                arrVal = arr(i).Split("~")
                If arrVal.Length < 16 Then Return

                Dim sb As StringBuilder = New StringBuilder()

                strPRowID = Trim(arrVal(0))
                If strPRowID = "" Then
                    strPRowID = CommonFxn.GenerateNewID("ShipmentTracking")
                    sb.Append("Insert Into ShipmentTracking (pRowID, LocID, SrNo, CustomerID, VendorID, InvoiceID, InvoiceNo, PONo, InvoiceAmt, DocumentRecDt, ExFactoryDt, ")
                    sb.Append(" CargoRecDt, StuffingDt, PortOfLoadingID, IsActualETD, ActualETD, IsActualETA, ActualETA, BLNo, AWBNo, VesselName, BillingDt, DocSentToCustomer, ")
                    sb.Append(" VendorPaymentRecDt, DocCourierNo, CourierCompanyName, StageID, recAddUser, recUser, Remarks, PlanningNo, SampleNo)")
                    sb.Append("Values (")
                    sb.Append("'") : sb.Append(strPRowID)
                    sb.Append("','") : sb.Append(CommonFxn.ApplicationValues.Item("Location"))
                    sb.Append("','") : sb.Append(Trim(arrVal(1)))  ' SrNo
                    sb.Append("',") : sb.Append(IIf(Trim(arrVal(2)) = "", "NULL", "'" & Trim(arrVal(2)) & "'"))        ' CustomerID
                    sb.Append(",") : sb.Append(IIf(Trim(arrVal(3)) = "", "NULL", "'" & Trim(arrVal(3)) & "'"))        ' VendorID
                    sb.Append(",'") : sb.Append(arrVal(4))        ' InvoiceID
                    sb.Append("','") : sb.Append(arrVal(5))        ' InvoiceNo
                    sb.Append("','") : sb.Append(arrVal(6))        ' PONo
                    sb.Append("',") : sb.Append(arrVal(7))         ' InvoiceAmt
                    sb.Append(",") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(8))))) ' DocumentRecDt
                    sb.Append(",") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(9))))) ' ExFactoryDt
                    sb.Append(",") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(10))))) ' CargoRecDt
                    sb.Append(",") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(11))))) ' StuffingDt
                    sb.Append(",'") : sb.Append(arrVal(12))         ' PortOfLoading
                    sb.Append("',") : sb.Append(arrVal(13))        ' IsActualETD
                    sb.Append(",") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(14))))) ' ActualETD
                    sb.Append(",") : sb.Append(arrVal(15))         ' IsActualETA
                    sb.Append(",") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(16))))) ' ActualETA
                    sb.Append(",'") : sb.Append(arrVal(17))         ' BL No
                    sb.Append("','") : sb.Append(arrVal(26))        ' AWB No
                    sb.Append("','") : sb.Append(arrVal(27))        ' Vessel Name

                    sb.Append("',") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(18))))) ' BillingDt
                    sb.Append(",") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(19))))) ' DocSentToCustomer
                    sb.Append(",") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(20))))) ' VendorPaymentRecDt
                    sb.Append(",'") : sb.Append(arrVal(21))         ' DocCourierNo
                    sb.Append("','") : sb.Append(arrVal(22))         ' CourierCompanyName
                    sb.Append("','") : sb.Append(arrVal(23))         ' StageID

                    sb.Append("','") : sb.Append(CommonFxn.User.ID)
                    sb.Append("','") : sb.Append(CommonFxn.User.ID)
                    sb.Append("','") : sb.Append(arrVal(28))        ' Remarks
                    sb.Append("','") : sb.Append(arrVal(29))        ' Planning No.
                    sb.Append("','") : sb.Append(arrVal(30))        ' Sample No.
                    sb.Append("')")
                Else

                    sb.Append("Update ShipmentTracking Set ")
                    sb.Append("SrNo = '") : sb.Append(Trim(arrVal(1)))        ' SrNo
                    sb.Append("',InvoiceID = '") : sb.Append(arrVal(4))         ' InvoiceID

                    If arrVal(4) = "" Then
                        sb.Append("',InvoiceNo = '") : sb.Append(arrVal(5))
                    End If

                    sb.Append("',PONo = '") : sb.Append(arrVal(6))              ' PONo
                    sb.Append("',InvoiceAmt = ") : sb.Append(arrVal(7))         ' InvoiceAmt
                    sb.Append(",DocumentRecDt=") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(8))))) ' DocumentRecDt
                    sb.Append(",ExFactoryDt=") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(9))))) ' ExFactoryDt
                    sb.Append(",CargoRecDt=") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(10))))) ' CargoRecDt
                    sb.Append(",StuffingDt=") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(11))))) ' StuffingDt
                    sb.Append(",PortOfLoadingID = '") : sb.Append(arrVal(12))         ' PortOfLoading

                    sb.Append("',IsActualETD = ") : sb.Append(arrVal(13))           ' IsActualETD
                    sb.Append(",ActualETD = ") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(14), 0)))) ' ActualETD
                    sb.Append(",IsActualETA = ") : sb.Append(arrVal(15))             ' IsActualETA
                    sb.Append(",ActualETA = ") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(16))))) ' ActualETA

                    sb.Append(",BLNo = '") : sb.Append(arrVal(17))         ' BLNo
                    sb.Append("',AWBNo = '") : sb.Append(arrVal(26))         ' AWB No
                    sb.Append("',VesselName = '") : sb.Append(arrVal(27))         ' Vessel Name
                    sb.Append("',BillingDt = ") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(18)))))        ' BillingDt
                    sb.Append(",DocSentToCustomer = ") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(19)))))         ' DocSentToCustomer
                    sb.Append(",VendorPaymentRecDt = ") : sb.Append(CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(20)))))  ' VendorPaymentRecDt
                    sb.Append(",DocCourierNo = '") : sb.Append(arrVal(21))         ' DocCourierNo
                    sb.Append("',CourierCompanyName = '") : sb.Append(arrVal(22))         ' CourierCompanyName
                    sb.Append("',StageID = '") : sb.Append(arrVal(23))         ' StageID
                    sb.Append("',Remarks = '") : sb.Append(arrVal(28))         ' Remarks
                    sb.Append("',PlanningNo = '") : sb.Append(arrVal(29))         ' Planning No.
                    sb.Append("',SampleNo = '") : sb.Append(arrVal(30))         ' Sample No.

                    sb.Append("',recDt = getDate()")
                    sb.Append(",recUser = '") : sb.Append(CommonFxn.User.ID)
                    sb.Append("' Where pRowID = '") : sb.Append(strPRowID) : sb.Append("'")
                End If

                If CommonFxn.ExecuteQuery(sb.ToString()) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could Not Update Records!")
                    Return
                End If

                'modLog.UpdateModLog(dtModLog)

                If (Not SavePackingInfo(arrVal(25), strPRowID)) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Return
                End If

            Next

            CommonFxn.ExecuteQuery("Commit Tran")

            ' ReLoad Data
            LoadDataTables()

            ' Send Email Alert if any
            CheckStageChange()

        End Sub

        Function SavePackingInfo(ByVal SaveString As String, ByVal ShipmentTrackingID As String) As Boolean
            Dim sVal, arr(), arrVal(), strPRowID As String

            sVal = SaveString
            If sVal = "" Then Return True

            arr = Split(sVal, "^")

            For i = 0 To arr.Length - 1
                arrVal = arr(i).Split("!")
                If arrVal.Length < 6 Then Return True

                Dim sb As StringBuilder = New StringBuilder()

                strPRowID = Trim(arrVal(0))
                If strPRowID = "" Then
                    strPRowID = CommonFxn.GenerateNewID("ShipmentTracking_Packing")
                    sb.Append("Insert Into ShipmentTracking_Packing (pRowID, LocID, ShipmentTrackingID, InvoicePackID, CBM, CartonCount, ContainerTypeID, ContainerNo,")
                    sb.Append(" recAddUser, recUser)")
                    sb.Append("Values ('")
                    sb.Append(strPRowID)
                    sb.Append("','") : sb.Append(CommonFxn.ApplicationValues.Item("Location"))
                    sb.Append("','") : sb.Append(ShipmentTrackingID)
                    sb.Append("','") : sb.Append(Trim(arrVal(1)))       ' InvoicePackID
                    sb.Append("',") : sb.Append(Trim(arrVal(2)))        ' CBM
                    sb.Append(",") : sb.Append(Trim(arrVal(3)))         ' CartonCount
                    sb.Append(",'") : sb.Append(Trim(arrVal(4)))        ' ContainerType
                    sb.Append("','") : sb.Append(Trim(arrVal(5)))       ' ContainerNo

                    sb.Append("','") : sb.Append(CommonFxn.User.ID)
                    sb.Append("','") : sb.Append(CommonFxn.User.ID)
                    sb.Append("')")
                Else
                    sb.Append("Update ShipmentTracking_Packing Set ")

                    sb.Append("CBM = ") : sb.Append(Trim(arrVal(2)))
                    sb.Append(",CartonCount = ") : sb.Append(Trim(arrVal(3)))
                    sb.Append(",ContainerTypeID = '") : sb.Append(Trim(arrVal(4)))
                    sb.Append("',ContainerNo = '") : sb.Append(Trim(arrVal(5)))
                    sb.Append("',recDt = getDate()")
                    sb.Append(",recUser = '") : sb.Append(CommonFxn.User.ID)
                    sb.Append("' Where pRowID = '") : sb.Append(strPRowID) : sb.Append("'")
                End If

                If CommonFxn.ExecuteQuery(sb.ToString()) < 0 Then
                    ErrorCode2Msg("Could Not Update Packing Info!")
                    Return False
                End If
            Next
            Return True
        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = IIf(Trim(str0ErrCode) = "", False, True)
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#End Region

#Region " Process "
        <System.Web.Services.WebMethod()> _
        Public Shared Function Process(ByVal ID As String, ByVal iRow As Integer) As String
            Dim CommonFxn = HttpContext.Current.Session("CommonFxn")
            Dim ds As DataSet = CommonFxn.GetData("Exec ShipmentTracking_Import_DSR " & _
                              " @LocID = '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                              " @ShipmentTrackingID = '" & ID & "'," & _
                              " @recUserID = '" & CommonFxn.User.ID & "'")
            If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
                Return iRow & "Unable to Process Data."
            End If
            Return iRow & "|" & ds.Tables(0).Rows(0)(0)
        End Function
#End Region

#Region " Email "
        Private Sub btnSendMail_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSendMail.ServerClick
            Dim sVal As String

            sVal = Request("hdSaveString")
            If sVal = "" Then Exit Sub

            LoadShipmentTracking(sVal)

        End Sub

        Private Function LoadShipmentTracking(ByVal pRowIDs As String) As Boolean

            Dim strQry, sHtml As String
            Dim RowCounter As Integer
            Dim sbHTML As StringBuilder = New StringBuilder()

            sHtml = "" : RowCounter = 0

            strQry = " Select st.pRowID, st.SrNo, st.CustomerID, cust.DisplayName As Customer, " & _
                " ISNULL(st.VendorID,'') As VendorID, ven.DisplayName As Vendor, st.InvoiceNo, " & _
                " ISNULL(NULLIF(st.InvoiceID,''),Inv.pRowID) As InvoiceID, " & _
                " st.PONo, ISNULL(st.InvoiceAmt,0) As InvoiceAmt, Replace(Convert(varchar(11), st.DocumentRecDt,106),' ', '-') As DocumentRecDt, " & _
                " Replace(Convert(varchar(11), st.ExFactoryDt,106),' ', '-') As ExFactoryDt, Replace(Convert(varchar(11), st.CargoRecDt,106),' ', '-') As CargoRecDt, " & _
                " Replace(Convert(varchar(11), st.StuffingDt,106),' ', '-') As StuffingDt, ISNULL(gdPort.MainDescr,'') As PortOfLoading, " & _
                " Replace(Convert(varchar(11), st.ActualETD,106),' ', '-') As ActualETD, ISNULL(st.IsActualETD,0) As IsActualETD, st.BLNo, Replace(Convert(varchar(11), st.ActualETA,106),' ', '-') As ActualETA, ISNULL(st.IsActualETA,0) As IsActualETA, st.BillingDt, st.DocSentToCustomer, " & _
                " Replace(Convert(varchar(11), st.VendorPaymentRecDt,106),' ', '-') As VendorPaymentRecDt, st.DocCourierNo, ISNULL(gdStage.MainDescr,'') As Stage, " & _
                " st.CourierCompanyName, st.StageID, st.IsProcessed, " & _
                " " & _
                " stp.InvoicePackID, ISNULL(stp.CBM, 0.0) As CBM, ISNULL(stp.CartonCount,0) As CartonCount, gdContainer.MainDescr As ContainerType, stp.ContainerNo, " & _
                " " & _
                " Replace(Convert(varchar(11), (Select Max(QRHdr.InspectionDt) From QRFeedBackHdr QRHdr Inner Join QRPOItemDtl dtl on dtl.QRHdrID = QRHdr.pRowID " & _
                "   Inner Join POItemDtl PODtl on PODtl.pRowID = dtl.POItemDtlRowID Inner Join POItemHdr POIH on POIH.pRowID = PODtl.POItemHdrID " & _
                "   Inner Join InvoicePODtl iDtl on iDtl.POItemHdrID = POIH.pRowID Where iDtl.InvHdrID = Inv.pRowID " & _
                " ),106),' ', '-') As InspDate, ISNULL(st.PlanningNo,'') As PlanningNo, ISNULL(st.Remarks,'') As Remarks " & _
                " " & _
                " From ShipmentTracking st " & _
                " Left Join AssoHeader cust on cust.pRowID = st.CustomerID " & _
                " Left Join AssoHeader ven on ven.pRowID = st.VendorID " & _
                " Left Join InvoiceHdr Inv " & _
                "       on Inv.pRowID = ISNULL(NULLIF(st.InvoiceID,''), (Select Top 1 pRowID From InvoiceHdr iHdr Where iHdr.CustomerID = cust.pRowID And iHdr.VendorID = ven.pRowID " & _
                "       And iHdr.InvNo = st.InvoiceNo And iHdr.AWBNo is null Order by InvDt desc)) " & _
                " Left Join ShipmentTracking_Packing stp on stp.ShipmentTrackingID = st.pRowID " & _
                " Left Join GenMst gdStage on gdStage.pGenRowID = st.StageID " & _
                " Left Join GenMst gdPort on gdPort.pGenRowID = st.PortOfLoadingID " & _
                " Left Join GenMst gdContainer on gdContainer.pGenRowID = stp.ContainerTypeID " & _
                " Where 1=1 And st.pRowID in (" & pRowIDs & ")" & _
                " Order by PlanningNo, st.SrNo "

            Dim Dataset = CommonFxn.GetData(strQry)

            ' Generate HTML

            ' Build Style
            ShipmentTracking_BuildStyle(sbHTML)

            ' Build Table Heading
            ShipmentTracking_BuildHeading(sbHTML)

            ' Build Table Rows
            ShipmentTracking_BuildRow(Dataset.Tables(0), sbHTML)

            Dim sendMail As SendingMails = New SendingMails(CommonFxn)
            Dim id = sendMail.DraftMail("BuyerEase : Shipment Tracking", sbHTML.ToString(), "")

            Response.Write("<script>window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Email/SendEmail.aspx?OptionID=301060000&pRowID=" & id & "','_blank');</script>")

            Return True
        End Function

        Sub ShipmentTracking_BuildRow(ByRef dt As DataTable, ByRef sbHTML As StringBuilder)
            Dim stID As String = ""
            Dim RowCounter As Integer = 0

            For i = 0 To dt.Rows.Count - 1
                If stID = Trim(dt.Rows(i)("pRowID")) Then
                    Continue For
                End If

                RowCounter = RowCounter + 1
                stID = Trim(dt.Rows(i)("pRowID"))

                sbHTML.Append("<tr height='22px'>")

                ' Planning No.
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("PlanningNo") & "</td>")

                ' Customer
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("Customer") & "</td>")

                ' Vendor
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("Vendor") & "</td>")

                ' Invoce No
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("InvoiceNo") & "</td>")

                ' PO Nos
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("PONo") & "</td>")

                ' Invoice Amt
                sbHTML.Append("<td nowrap align='right' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("InvoiceAmt") & "</td>")

                ' Inspection Date
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("InspDate") & "</td>")

                ' Cargo Received Date
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("CargoRecDt") & "</td>")

                ' Stuffing Date
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("StuffingDt") & "</td>")

                ' Invoice Packing Details
                sbHTML.Append("<td nowrap align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2'>")

                ShipmentTracking_BuildPackingHTML(dt, stID, sbHTML)

                sbHTML.Append("</td>")

                ' Remarks
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("Remarks") & "</td>")

                ' Actual ETD
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("ActualETD") & "</td>")

                ' BL or AWB Or Vessel Name
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("BLNo") & "</td>")

                ' ETA
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("ActualETA") & "</td>")

                ' Vendor Payment Received Date
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("VendorPaymentRecDt") & "</td>")

                ' Stage
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dt.Rows(i)("Stage") & "</td>")

                sbHTML.Append("</tr>")

            Next
            sbHTML.Append("</table>")
        End Sub

        Sub ShipmentTracking_BuildPackingHTML(ByRef dt As DataTable, ByVal stID As String, ByRef sbHTML As StringBuilder)
            ' Build Heading
            sbHTML.Append("<table cellspacing='0' border='0' width='100%'><tr class='silver'>")
            sbHTML.Append("<td class='' align='center'>CBM</td>")
            sbHTML.Append("<td align='center' class='BorderLeftSilver'>Carton Count</td>")
            sbHTML.Append("<td align='center' class='BorderLeftSilver'>AIR LCL/FCL</td>")
            sbHTML.Append("<td align='center' class='BorderLeftSilver'>Container</td>")
            sbHTML.Append("</tr>")

            ' Bind Rows
            Dim dr() As DataRow
            dr = dt.Select("pRowID = '" & stID & "'")

            For i = 0 To dr.Length - 1
                sbHTML.Append("<tr>")
                sbHTML.Append("<td nowrap align='right' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dr(i)("CBM") & "</td>")
                sbHTML.Append("<td nowrap align='right' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dr(i)("CartonCount") & "</td>")
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dr(i)("ContainerType") & "</td>")
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & dr(i)("ContainerNo") & "</td>")
                sbHTML.Append("</tr>")
            Next
            sbHTML.Append("</table>")
        End Sub

        Sub ShipmentTracking_BuildHeading(ByRef sbHTML As StringBuilder)

            sbHTML.Append("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            sbHTML.Append("<tr class='silver' height='22px'>")

            ' Planning No
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Planning Description&nbsp;</td>")

            ' Customer
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Customer&nbsp;</td>")

            ' Vendor
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Vendor&nbsp;</td>")

            ' Invoice No
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Invoice&nbsp;</td>")

            ' PO Nos
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;PO&nbsp;</td>")

            ' Invoice Amt
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Invoice Amt&nbsp;</td>")
           
            ' Inspection Date
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Insp. Date&nbsp;</td>")
          
            ' Cargo Received Date
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Cargo Received Date&nbsp;</td>")

            ' Stuffing Date
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Stuffing Date&nbsp;</td>")

            ' Invoice Packing Details
            sbHTML.Append("<td nowrap align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Invoice Packing Details&nbsp;</td>")

            ' Remarks
            sbHTML.Append("<td nowrap align='center' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Remarks&nbsp;</td>")

            ' Actual ETD
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;ETD&nbsp;</td>")

            ' BL or AWB Or Vessel Name
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;BL No.&nbsp;</td>")

            ' ETA
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;ETA&nbsp;</td>")

            ' Vendor Payment Received Date
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Vendor Payment Received Date&nbsp;</td>")

            ' Stage
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Stage&nbsp;</td>")

            sbHTML.Append("</tr>")
        End Sub

        Sub ShipmentTracking_BuildStyle(ByRef sbHTML As StringBuilder)
            sbHTML.Append("<style type='text/css'>")
            sbHTML.Append("table {font-family:verdana;font-size:11px;}")
            sbHTML.Append(".BorderLeftSilver {border-left: silver thin solid;}")
            sbHTML.Append(".BorderRightSilver {border-right: silver thin solid;}")
            sbHTML.Append(".BorderTopSilver {border-top: silver thin solid;}")
            sbHTML.Append(".BorderBottomSilver {border-bottom: silver thin solid;}")
            sbHTML.Append(".questext2 {color:#333333;text-decoration:none;font-size:11px;cursor: default;}")
            sbHTML.Append(".Bold {font-weight:bold;}")
            sbHTML.Append(".silver {background-color:#e2e2e2;}")
            sbHTML.Append("</style>")
        End Sub
#End Region

#Region " Email Alert "
        Private Sub CheckStageChange()
            Dim strQry As String

            strQry = "Select ModLog.ContextID, cust.Name As Customer, ven.Name As Vendor, st.InvoiceNo, ModLog.ChangeDescr, ModLog.recDt, ISNULL(umLR.Email,'') As LR_Email, " & _
                " ISNULL((Select Top 1 umMR.Email From POHdr " & _
                "   Inner join SubTeamHeader MR on MR.pRowID = POHdr.MRTeam " & _
                "   Inner Join UserMaster umMR on umMR.pUserID = MR.HeadUserID Where POHdr.pRowID in (Select Data From dbo.Split(st.POIDs,','))),'') As MR_Email, " & _
                " ISNULL(st.PlanningNo,'') As PlanningNo " & _
                " From ModLog " & _
                " Inner Join ShipmentTracking st on st.pRowID = ModLog.ContextID " & _
                " Left Join AssoHeader cust on cust.pRowID = st.CustomerID " & _
                " Left Join AssoHeader ven on ven.pRowID = st.VendorID " & _
                " Left Join InvoiceHdr iHdr on iHdr.pRowID = st.InvoiceID " & _
                " Left Join SubTeamHeader LR on LR.pRowID = iHdr.LRID " & _
                " Left Join UserMaster umLR on umLR.pUserID = LR.HeadUserID " & _
                " Where ContextTable = 'ShipmentTracking' And ContextType = '032' And EmailSent is null " & _
                " Order by recDt"

            ds = CommonFxn.GetData(strQry)

            If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
                Return
            End If

            Dim strUpdateString As String = ""
            Dim sbHTML As StringBuilder = New StringBuilder()

            ' Build Style
            ShipmentTracking_BuildStyle(sbHTML)

            sbHTML.Append("Stage changed in following Invoice(s)<br/><br/>")

            ' Build Table Heading
            EmailAlert_BuildTableHeading(sbHTML)

            For i = 0 To ds.Tables(0).Rows.Count - 1

                sbHTML.Append("<tr height='22px'>")

                ' Planning No.
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & ds.Tables(0).Rows(i)("PlanningNo") & "</td>")

                ' Customer
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & ds.Tables(0).Rows(i)("Customer") & "</td>")

                ' Vendor
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & ds.Tables(0).Rows(i)("Vendor") & "</td>")

                ' Invoce No
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & ds.Tables(0).Rows(i)("InvoiceNo") & "</td>")

                ' Change Description
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver questext2'>&nbsp;" & ds.Tables(0).Rows(i)("ChangeDescr") & "</td>")

                ' Modified On
                sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderRightSilver BorderBottomSilver questext2'>&nbsp;" & Convert.ToDateTime(ds.Tables(0).Rows(i)("recDt")).ToString("dd-MMM-yyyy hh:mm tt") & "</td>")

                sbHTML.Append("</tr>")

                strUpdateString &= IIf(strUpdateString <> "", ",", "") & Trim(ds.Tables(0).Rows(i)("ContextID"))

            Next

            sbHTML.Append("</table>")

            CommonFxn.GetData("Update ModLog Set EmailSent = 1 Where ContextTable = 'ShipmentTracking' And ContextType = '032' And ContextID in ('" & Replace(strUpdateString, ",", "','") & "')")

            Dim sendMail As SendingMails = New SendingMails(CommonFxn)
            DraftMailID = sendMail.DraftMail("BuyerEase - Invoice Stage Change", sbHTML.ToString(), "")

            'Response.Write("<script>window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Email/SendEmail.aspx?OptionID=301060000&pRowID=" & id & "','_blank');</script>")

        End Sub

        Sub EmailAlert_BuildTableHeading(ByRef sbHTML As StringBuilder)
            sbHTML.Append("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            sbHTML.Append("<tr class='silver' height='22px'>")

            ' Planning No.
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Planning Description&nbsp;</td>")

            ' Customer
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Customer&nbsp;</td>")

            ' Vendor
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Vendor&nbsp;</td>")

            ' Invoice No
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Invoice&nbsp;</td>")

            ' Change Description
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Change Description&nbsp;</td>")

            ' Modified On
            sbHTML.Append("<td nowrap align='left' valign='middle' class='BorderLeftSilver BorderRightSilver BorderBottomSilver BorderTopSilver questext2 Bold'>&nbsp;Modified On&nbsp;</td>")

            sbHTML.Append("</tr>")
        End Sub
#End Region

#Region " Delete Invoices "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i As Int16
            Dim strTemp, arrCheck(), arrChk() As String
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                strTemp = RemoveInvoice(arrCheck(i))
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(Trim(strTemp) = "", 1, 0) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
            Next
            LoadDataTables()

        End Sub

        Public Function RemoveInvoice(ByVal strInvoiceID As String) As String
            Dim intCanDelete As Int16
            intCanDelete = 0
            CommonFxn.ExecuteQuery("Begin Tran")

            ' -- Delete Shipment Tracking Invoice Packing -------------------
            If intCanDelete >= 0 Then
                strQry = "Delete from ShipmentTracking_Packing where ShipmentTrackingID = '" & strInvoiceID & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If
            ' ---------------------------------------------------------------

            ' -- Invoice Header ---------------------------------------------
            If intCanDelete >= 0 Then
                strQry = "Delete from ShipmentTracking where pRowID = '" & strInvoiceID & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If
            ' ---------------------------------------------------------------

            If intCanDelete < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Return "Could not Delete this Invoice"
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End Function
#End Region

#Region " Close "
        <System.Web.Services.WebMethod()> _
        Public Shared Function Close(ByVal ID As String, ByVal iRow As Integer) As String
            Dim CommonFxn = HttpContext.Current.Session("CommonFxn")
            Dim qry As String

            qry = "Update ShipmentTracking Set IsProcessed = 1, recUser = '" & CommonFxn.User.ID & "', recDt = getDate() Where pRowID = '" & ID & "'; Select 1"
            Dim ds As DataSet = CommonFxn.GetData(qry)

            If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
                Return iRow & "Unable to Close."
            End If
            Return iRow & "|"
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("ShippingJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/Addons/ShipmentTracking.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SHIPMENTTRACKING', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            


            sbScript.Append("$(document).ready(function () { " & vbNewLine)
            sbScript.Append("});")

            sbScript.Append("function SearchInvoice(iRow, txt, hd, hdCustomerID, hdVendorID, txtPO, txtInvAmt, txtDocRecDt, txtExFactory, txtPortOfLoading) {" & vbNewLine)
            sbScript.Append("   $(txt).autocomplete({" & vbNewLine)
            sbScript.Append("       source: function (request, response) {" & vbNewLine)
            sbScript.Append("           $.ajax({" & vbNewLine)
            sbScript.Append("               url: '../Shipping/ShipmentTracking.aspx/GetInvoiceList'," & vbNewLine)
            sbScript.Append("               data: ""{'CustomerID':'"" + $(hdCustomerID).val() + ""', 'VendorID':'"" + $(hdVendorID).val() + ""', 'Prefix':'"" + $(txt).val() + ""'}"", " & vbNewLine)
            sbScript.Append("               dataType: 'json', " & vbNewLine)
            sbScript.Append("               type: 'POST'," & vbNewLine)
            sbScript.Append("               contentType: 'application/json; charset=utf-8'," & vbNewLine)
            sbScript.Append("               success: function (data) { " & vbNewLine)
            sbScript.Append("                   response($.map(data.d, function (item) {" & vbNewLine)
            sbScript.Append("                       return {" & vbNewLine)
            sbScript.Append("                           label: item.split('|')[0]," & vbNewLine)
            sbScript.Append("                           val: item.split('|')[1]," & vbNewLine)
            sbScript.Append("                           PO: item.split('|')[2]," & vbNewLine)
            sbScript.Append("                           InvAmt: item.split('|')[3]," & vbNewLine)
            sbScript.Append("                           DocRecDt: item.split('|')[4]," & vbNewLine)
            sbScript.Append("                           ExFactory: item.split('|')[5]," & vbNewLine)
            sbScript.Append("                           PortOfLoadingDescr: item.split('|')[6]," & vbNewLine)
            sbScript.Append("                           InvoicePack: item.split('|')[7]," & vbNewLine)
            sbScript.Append("                           InspDate: item.split('|')[8]," & vbNewLine)
            sbScript.Append("                           PortOfLoading: item.split('|')[9]" & vbNewLine)
            sbScript.Append("                       }" & vbNewLine)
            sbScript.Append("                   }))" & vbNewLine)
            sbScript.Append("               }," & vbNewLine)
            sbScript.Append("               error: function (response) {" & vbNewLine)
            sbScript.Append("                   alert(response.responseText);" & vbNewLine)
            sbScript.Append("               }," & vbNewLine)
            sbScript.Append("               failure: function (response) {" & vbNewLine)
            sbScript.Append("                   alert(response.responseText); " & vbNewLine)
            sbScript.Append("               } " & vbNewLine)
            sbScript.Append("           }); " & vbNewLine)
            sbScript.Append("       }," & vbNewLine)
            sbScript.Append("       select: function (e, i) {" & vbNewLine)
            sbScript.Append("           $(hd).val(i.item.val);" & vbNewLine)
            sbScript.Append("           $('#hd_InvoiceNo_' + iRow).val(i.item.label);" & vbNewLine)
            sbScript.Append("           $(txtPO).val(allTrim(i.item.PO));" & vbNewLine)
            sbScript.Append("           $(txtInvAmt).val(Math.round(i.item.InvAmt));" & vbNewLine)
            sbScript.Append("           $(txtDocRecDt).val(i.item.DocRecDt);" & vbNewLine)
            sbScript.Append("           $(txtExFactory).val(i.item.ExFactory);" & vbNewLine)
            sbScript.Append("           $(txtPortOfLoading).val(i.item.PortOfLoadingDescr);" & vbNewLine)
            sbScript.Append("           $('#txtST_InspDt_' + iRow).val(i.item.InspDate);" & vbNewLine)
            sbScript.Append("           $('#hd_PortOfLoadingID_' + iRow).val(i.item.PortOfLoading);" & vbNewLine)
            'sbScript.Append("           OnPOSelect(iRow);" & vbNewLine)
            sbScript.Append("           BindInvoicePackList(iRow, i.item.InvoicePack);" & vbNewLine)
            sbScript.Append("           setTimeout(function(){OnInvoiceChange(iRow);},100);" & vbNewLine)
            sbScript.Append("       }, " & vbNewLine)
            sbScript.Append("       minLength: 1" & vbNewLine)
            sbScript.Append("   }) " & vbNewLine)
            sbScript.Append("}; " & vbNewLine)

            '' ---- Bind Shipment Tracking Rows -------------------------------------
            sbScript.Append(BuildShipmentTrackingScript())
            '' ----------------------------------------------------------------------

            ' ---- C1 Calendar ------------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' -----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction() {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkST_Select_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('hd_ID_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least One Invoice'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to  remove selected Invoice(s) ?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

        Protected Function BuildShipmentTrackingScript() As String
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder
            Dim pRowID As String = ""
            Dim RowCounter As Integer = 0

            sbScript.Append("ShipmentTracking_setVars(0,0, '" & strStageCombo & "', '" & strContainerCombo & "');" & vbNewLine)

            For i = 0 To dtHdr.Rows.Count - 1
                If pRowID = Trim(dtHdr.Rows(i)("pRowID")) Then
                    ' Bind Invoice Packing Row
                    sbScript.Append(BuildShipmentTrackingPackingScript(i, RowCounter))
                    Continue For
                End If

                RowCounter = RowCounter + 1
                pRowID = Trim(dtHdr.Rows(i)("pRowID"))

                sbScript.Append("ShipmentTracking_addItem('")
                sbScript.Append(dtHdr.Rows(i)("pRowID")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("CustomerID")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("Customer")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("VendorID")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("Vendor")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("SrNo")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("InvoiceID")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("InvoiceNo")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("PONo")) : sbScript.Append("',")
                sbScript.Append(dtHdr.Rows(i)("InvoiceAmt")) : sbScript.Append(",'")
                sbScript.Append(dtHdr.Rows(i)("DocumentRecDt")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("InspDate")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("ExFactoryDt")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("CargoRecDt")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("StuffingDt")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("PortOfLoading")) : sbScript.Append("',")
                sbScript.Append(Val(dtHdr.Rows(i)("IsActualETD"))) : sbScript.Append(",'")
                sbScript.Append(dtHdr.Rows(i)("ActualETD")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("BLNo")) : sbScript.Append("',")
                sbScript.Append(Val(dtHdr.Rows(i)("IsActualETA"))) : sbScript.Append(",'")
                sbScript.Append(dtHdr.Rows(i)("ActualETA")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("BillingDt")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("DocSentToCustomer")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("VendorPaymentRecDt")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("DocCourierNo")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("CourierCompanyName")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("StageID")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("IsProcessed")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("AWBNo")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("VesselName")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("PortOfLoadingID")) : sbScript.Append("',")
                sbScript.Append(Val(dtHdr.Rows(i)("vGoodsValue"))) : sbScript.Append(",'")
                sbScript.Append(dtHdr.Rows(i)("Remarks")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("PlanningNo")) : sbScript.Append("','")
                sbScript.Append(dtHdr.Rows(i)("SampleNo")) : sbScript.Append("'")

                sbScript.Append(");") : sbScript.Append(vbNewLine)

                ' Bind Invoice Packing Row
                sbScript.Append(BuildShipmentTrackingPackingScript(i, RowCounter))
            Next
            sbScript.Append(" SetValueByID('hdCheckBoxCount', ''," & (RowCounter + 1) & ");")

            ' Add Blank Row
            sbScript.Append("ShipmentTracking_addItem('', '', '', '', '', '', '', '', '', 0, '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', 'False','','','',0,'','','');" & vbNewLine)
            sbScript.Append("AddInvoicePackingRow(" & RowCounter + 1 & ",'','','',0,0,'','');")

            Return sbScript.ToString()
        End Function

        Protected Function BuildShipmentTrackingPackingScript(ByVal i As Integer, ByVal RowCounter As Integer) As String
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            sbScript.Append(" AddInvoicePackingRow(")
            sbScript.Append(RowCounter) : sbScript.Append(",'")
            sbScript.Append(dtHdr.Rows(i)("STP_pRwoID")) : sbScript.Append("','")
            sbScript.Append(dtHdr.Rows(i)("ShipmentTrackingID")) : sbScript.Append("','")
            sbScript.Append(dtHdr.Rows(i)("InvoicePackID")) : sbScript.Append("',")
            sbScript.Append(dtHdr.Rows(i)("CBM")) : sbScript.Append(",")
            sbScript.Append(dtHdr.Rows(i)("CartonCount")) : sbScript.Append(",'")
            sbScript.Append(dtHdr.Rows(i)("ContainerTypeID")) : sbScript.Append("','")
            sbScript.Append(dtHdr.Rows(i)("ContainerNo"))
            sbScript.Append("');")
            Return sbScript.ToString()
        End Function

#End Region
    End Class

End Namespace
