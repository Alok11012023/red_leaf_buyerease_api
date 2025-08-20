Namespace BuyerEaseBH

    Partial Class InvoiceNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable

        Dim dtActivity As DataTable

        Public strOptionID, strInvHdrID, strParamString, strPOItemHdrID, strUserID, strParamText, arrParamString(), strRemoveStatus, sValue As String
        Public intDtFormat, intOpenMode, intLoadUserSelection, intActivityColumns, intPageSize, intSelectedPage, intTotalPages As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(InvoiceNav))
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))
            strParamString = Trim(Request("ParamInfo"))
            strPOItemHdrID = Trim(Request("POItemHdrID"))
            intLoadUserSelection = Val(Request("LoadUserSelection"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            strInvHdrID = Trim(Request("hdInvHdrID"))

            ' -- Advance Search String -------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("021", strParamText)
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            ' --------------------------------------------------------------
            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
                End If
            Next
            '--------------------------------------------------------------

            ' ----- Work on Paging ----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -------------------------------------------------------------

            If Not Page.IsPostBack Then btnSearchGo_ServerClick(sender, e)
            dtDtl = FillData()

            ' btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~71~71")) & "?')")
            Me.Title = "Invoice"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String

            ' == Load Invoice Data =========================================================================
            strSql = " Select Inv.pRowID, Convert(int, Inv.POType) As POTypeID, Inv.InvNo, Inv.InvDt, Inv.Status, " & _
                " Inv.GoodRecDt, Inv.DcoumentRecDt, Inv.ETD, Inv.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " Inv.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(Inv.LRID, '') as LRID, ISNULL(lrST.UserName,'') as LR, " & _
                " ISNULL(Inv.ShipVia, '') ShipVia, ISNULL(gd.MainDescr, '') ShipViaDescr, " & _
                " IsNulL(Inv.PreCarrigeBy,'') As PreCarrigeBy, IsNulL(Inv.PlaceReceipt,'') As PlaceReceipt, " & _
                " IsNulL(Inv.PortofLoading,'') As PortofLoading, IsNulL(GenL.MainDescr,'') As PortofLoadingDescr, " & _
                " IsNulL(Inv.PortofDischarge,'') As PortofDischarge, IsNulL(GenD.MainDescr,'') As PortofDischargeDescr, " & _
                " IsNulL(Inv.FinalDestinaton,'') As FinalDestinaton, " & _
                " IsNulL(Inv.ShipTo,'') As ShipTo, IsNulL(Inv.BillTo,'') As BillTo , Inv.recEnable,  " & _
                " ISNULL(Inv.AWBNO, '') As AWBNO, ISNULL(awb.AWBNo,'') As AwbBlNo, awb.AWBDate As AwbBlDate, ISNULL(awb.HAWBNo,'') As hAwbNo, " & _
                " ISNULL(Vessel.pRowID,'') As VesselID, ISNULL(Vessel.VesselDescr,'') As VesselDescr, " & _
                " Vessel.ETD As VesselETD, Vessel.ActETD As VesselActETD, " & _
                " Inv.vInvoiceValue, CurrencyDescr = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.Abbrv,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                " Inv.FCRNo, Inv.FCRDate, Inv.PaymentDueDt, Inv.DocSentDt, Inv.DocRcptDt, Inv.vPaid, Inv.PayDt, "

            If CommonFxn.User.ContactType = 1 Then      ' Customer
                strSql &= " (Case ISNULL(Inv.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then  ' Vendor
                strSql &= " (Case ISNULL(Inv.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '00' Else '-1' End) As TeamMode, "
            Else
                strSql &= " ISNULL((" & POFxn.GetLRTeamMode("Inv", CommonFxn.User.ID) & "),'-1') As TeamMode, "
            End If

            strSql &= " (Select Count(*) from Enclosures e1 Where e1.ContextType = '66' And e1.ContextID = Inv.pRowID) As EnclCount, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Inv.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Inv.recDt) recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName " & _
                " From InvoiceHdr Inv " & _
                " Left Join AssoHeader Cust On Cust.pRowID = Inv.CustomerID " & _
                " Left Join SubTeamHeader lrST on lrST.pRowID = Inv.LRID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = Inv.VendorID " & _
                " Left Join GenMst GenL On GenL.pGenRowID = Inv.PortofLoading " & _
                " Left Join GenMst GenD On GenD.pGenRowID = Inv.PortofDischarge " & _
                " Left Join GenMst GenC On GenC.pGenRowID = Inv.CurrencyID " & _
                " Left Join UserMaster um On um.pUserID = Inv.recUser " & _
                " Left join GenMst gd On gd.pGenRowID = Inv.ShipVia " & _
                " Left Join VesselAWBDtl awb On awb.pRowID = Inv.AWBNo " & _
                " Left Join VesselHeader vessel On vessel.pRowID = awb.VesselHdrID " & _
                " Left Join UserMaster Addum On Addum.pUserID = Inv.recAddUser " & _
                " Where 1=1"

            If CommonFxn.User.ContactType > 0 Then
                strSql &= " And " & IIf(CommonFxn.User.ContactType = 2, "Inv.VendorID", "Inv.CustomerID") _
                    & " = '" & CommonFxn.User.ContactID & "' "
                If CommonFxn.User.ContactType = 2 Then strSql &= " And Convert(int, Inv.POType) <> 41 "
                'If Trim(CommonFxn.User.AssoContactID) <> "" Then
                '    strSql &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePODtl InvDtl " & _
                '        "               Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                '        "               Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                '        "               Where InvDtl.InvHdrID = INV.pRowID " & _
                '        "                   And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & _
                '        "                               = '" & Trim(CommonFxn.User.AssoContactID) & "' ) "
                'End If
            End If

            ' -- PO Types --------------------------------------------
            'strSql &= " And Convert(int, Inv.POType) < 50 "
            'If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            '    strSql &= " And Convert(int, Inv.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
            'End If
            ' -- End - PO Types --------------------------------------

            If strList <> "" Then strSql &= " And " & strList

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or (Val(arrParamString(30)) = 0 And Trim(arrParamString(46)) <> "") Then
                strValue = IIf(Trim(arrParamString(46)) = "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                strSql &= " And (Inv.InvNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or ISNULL(awb.AWBNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or ISNULL(awb.HAWBNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or ISNULL(Vessel.VesselDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or Cust.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or Ven.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or lrST.UserName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or Inv.PreCarrigeBy Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or Inv.PlaceReceipt Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or GenL.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or GenD.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or gd.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or Inv.FinalDestinaton Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            ' -- End - Quick Search ----------------------------------
            ' ==============================================================================================

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 3, 4, 98, 99             ' 1 - Invoice Date; 2 - Good Receiving Date; 3 - Document Receiving; 4 - Ex-factory Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 4, "ExFactoryDt", IIf(Val(arrParamString(24)) = 3, "DcoumentRecDt", IIf(Val(arrParamString(24)) = 2, "GoodRecDt", "InvDt")))))
                    strSql &= " And Inv." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, Inv." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 31, 32, 33, 34, 35, 36         ' 31 - Debit Note Date; 32 - FCR Date; 33 - Payment Due Date; 34 - Document Sent Date; 35 - Document Receiving Date; 36 - Payment Date
                    strValue = IIf(Val(arrParamString(24)) = 36, "PayDt", IIf(Val(arrParamString(24)) = 35, "DocRcptDt", IIf(Val(arrParamString(24)) = 34, "DocSentDt", IIf(Val(arrParamString(33)) = 33, "PaymentDueDt", IIf(Val(arrParamString(24)) = 32, "FCRDate", "CommissionDt")))))
                    strSql &= " And Inv." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, Inv." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 11, 12, 13, 14, 15, 17, 18
                    If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        strValue = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "POItemHdr.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "POItemHdr.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "POItemHdr.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "POItemHdr.DeliveryDt"
                    End If
                    strSql &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                        "               Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                        "               Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                        "               Where InvDtl.InvHdrID = INV.pRowID " & _
                        "                   And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "                   And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "     ) "

                Case 21, 22, 23, 24, 25             ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In-store; 25 - AWB/BL Date
                    strValue = IIf(Val(arrParamString(24)) = 25, "awb.AwbDate", IIf(Val(arrParamString(24)) = 24, "vessel.ActETA", IIf(Val(arrParamString(24)) = 23, "vessel.ActETD", IIf(Val(arrParamString(24)) = 22, "vessel.ETA", "vessel.ActETD"))))
                    strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "


                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Status ----------------------------------------------
            If Trim(strPOItemHdrID) = "" Then
                Select Case Val(arrParamString(25))
                    Case 0         ' Open
                        strSql &= " And Inv.Status = '00' And Inv.AWBNo is null "
                    Case 20        ' Ready
                        strSql &= " And Inv.Status = '20' And Inv.AWBNo is null "
                    Case 30        ' Cancel
                        strSql &= " And Inv.Status = '50' And Inv.AWBNo is null "
                    Case 40        ' MR Approval is pending
                        strSql &= "  And Inv.AWBNo is null " & _
                            " And INV.pRowID in (Select InvItem.InvHdrID From InvoicePoDtl InvItem " & _
                            "               Where InvItem.InvHdrID = INV.pRowID And InvItem.MRApproval is null) "
                    Case 60        ' Loaded
                        strSql &= " And vessel.pRowID is not null And vessel.ActETD is null "
                    Case 70        ' Sailed-out
                        strSql &= " And vessel.ActETD is not null "
                    Case 81        ' Debit Note Pending
                        strSql &= " And vessel.ActETD is not null And Inv.CommissionDt is null"
                    Case 82        ' Debit Note Raised
                        strSql &= " And vessel.ActETD is not null And Inv.CommissionDt is not null"
                    Case 83        ' Payment Not Received
                        strSql &= " And vessel.ActETD is not null And Inv.PayDt is null"
                    Case 84        ' FCR Not Defined
                        strSql &= " And vessel.ActETD is not null And Inv.FCRDate is null"
                    Case 85        ' Docs Not Sent
                        strSql &= " And vessel.ActETD is not null And Inv.DocSentDt is null"
                    Case 86        ' DDocs not Received
                        strSql &= " And vessel.ActETD is not null And Inv.DocRcptDt is not null"
                    Case Else        'All
                        ' DO Nothing
                End Select
                ' -- End - Status ----------------------------------------
            End If
            ' -- PO Status -------------------------------------------
            If Val(arrParamString(26)) > 0 Then
                strSql &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                    "               Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                    "               Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                    "               Where InvDtl.InvHdrID = INV.pRowID "
                Select Case Val(arrParamString(26))
                    Case 8                      '00 -Open
                        strSql &= " And( Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20))  "
                    Case 10                      '10 - Pending to Approve
                        strSql &= " And( Convert(int,POHdr.Status) in (0,20) And Convert(int,POItemHdr.Status) in (0,20))  "
                    Case 70                      '10 - Pending to Approve
                        strSql &= " And( Convert(int,POHdr.Status) in (70) And Convert(int,POItemHdr.Status) in (0,20))  "
                    Case 20                     ' 20 - Hold
                        strSql &= " And ( (POHdr.Status = '20' And ISNULL(POItemHdr.Status,0) in (0,20) ) Or (Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
                    Case 50                     ' 50 - Cancelled
                        strSql &= " And ((POHdr.Status = '50' And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "

                    Case 65                     ' 65 - Closed
                        strSql &= " And ( (POHdr.Status = '65' And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                strSql &= " ) "
            End If
            ' -- End - PO Status -------------------------------------

            ' -- PO Type ---------------------------------------------
            If Val(arrParamString(27)) > 0 Then
                strSql &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                    "               Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                    "               Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                    "               Where InvDtl.InvHdrID = INV.pRowID " & _
                    "                   And POHdr.OrderType = " & (Val(arrParamString(27)) - 1) & " " & _
                    " ) "
            End If
            ' -- End - PO Type ---------------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(28)) <> "" Then
                strSql &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                    "               Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                    "               Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                    "               Where InvDtl.InvHdrID = INV.pRowID " & _
                    "                   And POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' " & _
                    " ) "
            End If
            ' -- End - PO Level --------------------------------------

            ' -- Items in Invoice ------------------------------------
            If Val(arrParamString(31)) > 0 Then
                strSql &= " And Inv.pRowID " & IIf(Val(arrParamString(31)) = 2, "not in", "in") & " " & _
                    " (Select cInvDtl.InvHdrID from InvoicePoDtl cInvDtl " & _
                    " Where cInvDtl.InvHdrID = Inv.pRowID ) "
            End If
            ' -- End - Items -----------------------------------------

            ' -- PO LOG Status ---------------------------------------
            If Trim(arrParamString(32)) <> "" Then strSql &= " and Inv.POLogID = '" & Trim(arrParamString(32)) & "' "
            ' -- End - PO LOG Status ---------------------------------

            ' -- Enclosures ------------------------------------------
            If Val(arrParamString(33)) > 0 Then
                strSql &= " And (Select Count(pRowID) from Enclosures e1 " & _
                    " Where e1.ContextType = '66' And e1.ContextID = Inv.pRowID) " & IIf(Val(arrParamString(33)) = 2, " < 1 ", " > 0 ") & " "
            End If
            ' -- End - Enclosures ------------------------------------

            ' -- Comments  -------------------------------------------
            Select Case Val(arrParamString(34))
                Case 1        ' Have comments unread
                    strSql &= " And (Select Count(*) from Comment c1 " & _
                        "               Where c1.ContextType = '66' And c1.ContextID = Inv.pRowID " & _
                        "                       /* Comment Not Read by User */ " & _
                        "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                                Where cl1.CommentHdrID = c1.pRowID " & _
                        "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                        "           ) > 0 "
                Case 2        ' Have comments
                    strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                        " Where c1.ContextType = '66' And c1.ContextID = Inv.pRowID) > 0 "
                Case Else        'All
                    ' - DO Nothing
            End Select
            ' -- End - Comments --------------------------------------

            ' -- Search ----------------------------------------------
            strValue = Trim(arrParamString(46))
            If Trim(strValue) <> "" Then
                Select Case Val(arrParamString(30))
                    Case 1                         ' Purchase Order
                        strSql &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                            " Inner Join POItemHdr ItemHdr On ItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                            " Inner Join POHdr POHdr On POHdr.pRowID = ItemHdr.POID " & _
                            " Where InvDtl.InvHdrID = INV.pRowID " & _
                            "       And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            "           ) " & _
                            "       ) "
                    Case 2                         ' Item
                        strSql &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                            " Inner Join POItemHdr ItemHdr On ItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                            " Left Join ItemMst On ItemHdr.ItemID = ItemMst.pRowID " & _
                            " Where InvDtl.InvHdrID = INV.pRowID " & _
                            "       And (ItemMst.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or ItemMst.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            "           Or ItemMst.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or ItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or ItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or ItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or ItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           ) " & _
                            "       ) "
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            If Trim(arrParamString(81)) <> "" Then strSql &= " And (Case When Convert(int, Inv.POType) < 50 Then ISNULL(Inv.CustomerID,'') Else ISNULL(Inv.CompanyID,'') End) " & _
                " " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            If Trim(arrParamString(82)) <> "" Then strSql &= " And (Case When Convert(int, Inv.POType) < 20 Or Convert(int, Inv.POType) > 50 Then ISNULL(Inv.VendorID,'') Else ISNULL(Inv.CompanyID,'') End) " & _
                " " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            If Trim(arrParamString(83)) <> "" Then strSql &= " And Inv.PortofLoading " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            If Trim(arrParamString(84)) <> "" Then strSql &= " And Inv.PortofDischarge " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            If Trim(arrParamString(85)) <> "" Then strSql &= " And Inv.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ")")
            If Trim(arrParamString(86)) <> "" Then strSql &= " And Inv.ShipVia " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")

            ' Season
            If Trim(arrParamString(87)) <> "" Then
                strSql &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                    " Inner Join POItemHdr ItemHdr On ItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                    " Inner Join POHdr POHdr On POHdr.pRowID = ItemHdr.POID " & _
                    " Where InvDtl.InvHdrID = INV.pRowID " & _
                    "       And POHdr.SeasonID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & _
                    "   ) "
            End If

            ' Project Name
            If Trim(arrParamString(88)) <> "" Then
                strSql &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                    " Inner Join POItemHdr ItemHdr On ItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                    " Inner Join POHdr POHdr On POHdr.pRowID = ItemHdr.POID " & _
                    " Where InvDtl.InvHdrID = INV.pRowID " & _
                    "       And POHdr.ProjectName " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & _
                    "   ) "
            End If
            ' -- End - Selection Criteria ----------------------------

            ' -- Search for a PO Item --------------------------------
            If Trim(strPOItemHdrID) <> "" Then
                strSql &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                    " Where InvDtl.POItemHdrID = '" & Replace(Trim(strPOItemHdrID), "'", "''") & "' " & _
                    "       And InvDtl.InvHdrID = INV.pRowID ) "
            End If
            ' -- End - Search for a PO Item --------------------------

            ' --------------------------------------------------------
            strSql = "select tbl.* from (" & strSql & ") tbl Where tbl.TeamMode >=0 " & _
                " Order By tbl.pRowID Desc "
            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)

            ' --- To Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------

        End Function
        Public Sub FillGrid()
            'btnRemove.Visible = False

            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim j, intLoop, intAct, intAllCommentCount, intUnreadCommentCount As Integer
            Dim strQry, strAnchorPOEntry, strValue, strValue1, strValue2, strPOString, strItemString, strPONo As String
            Dim blnCoordination, blnSales, blnDelete As Boolean
            '--------------------------------

            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnCoordination = dtDtl.Select("POTypeID < 20").Length > 0
            blnSales = dtDtl.Select("POTypeID > 20").Length > 0

            '----------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='6' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~71~71")) & "&nbsp;</td>")
            ' silver Bold XXSmall BorderLeftWhite
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Customer</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>" & IIf(blnCoordination And blnSales, "Exporter", IIf(blnSales, "Company", "Vendor")) & "</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>L R</td>")
            'silver BorderLeftWhite Bold XXSmall
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>PO No.</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Item(s)</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Invoice<br />Value</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Port of Loading</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Port of Discharge</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Ship Via</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Final Destianation</td>")
            If blnDelete Then
                'silver BorderLeftWhite BorderRightWhite Bold XXSmall
                Response.Write("<td align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
                Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemove','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                ' -- Get PO Item Details ----------------------------------
                strQry = " Select Dtl.pRowID, ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(Hdr.ItemSet,'') As ItemSet, " & _
                    " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                    " ISNULL(Hdr.ColorID,''), ISNULL(genClr.MainDescr,'') As ColorDescr, " & _
                    " PO.Status As POStatus, Hdr.Status As POItemStatus, " & _
                    " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                    " ISNULL(PO.IIPONo,'') As IIPONo " & _
                    " From InvoicePODtl Dtl " & _
                    " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.POItemHdrID   " & _
                    " Inner Join POHDR PO on PO.pRowID = Hdr.POID   " & _
                    " Left Join ItemMst DtlItm On DtlItm.pRowID = Hdr.ItemID  " & _
                    " Left join GenMst genClr On genClr.pGenRowID = Hdr.ColorID And genClr.GenID = '010' " & _
                    " Where Dtl.InvHdrID = '" & dtDtl.Rows(j).Item("pRowID") & "' "
                Dataset = CommonFxn.GetData(strQry)

                strValue = "" : strPOString = "" : strItemString = ""
                For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                    strValue = IIf(Val(Dataset.Tables(0).Rows(intLoop).Item("POStatus")) = 20 Or Val(Dataset.Tables(0).Rows(intLoop).Item("POStatus")) = 50, "<span class='ErrorMessage'>", "")
                    If Trim(Dataset.Tables(0).Rows(intLoop).Item("PONO")) = "" Then
                        strValue &= Trim(Dataset.Tables(0).Rows(intLoop).Item("IIPONo"))
                    Else
                        strValue &= Mid(Trim(Dataset.Tables(0).Rows(intLoop).Item("PONO")), 1, 30)
                        If Len(Trim(Dataset.Tables(0).Rows(intLoop).Item("PONO"))) > 30 Then strValue &= "..."
                    End If
                    strValue &= IIf(Val(Dataset.Tables(0).Rows(intLoop).Item("POStatus")) = 20 Or Val(Dataset.Tables(0).Rows(intLoop).Item("POStatus")) = 50, "</span>", "")
                    If InStr(strPOString, strValue) < 1 Then strPOString &= IIf(Trim(strPOString) = "", "", ", ") & strValue

                    strValue = IIf(Val(Dataset.Tables(0).Rows(intLoop).Item("POItemStatus")) = 20 Or Val(Dataset.Tables(0).Rows(intLoop).Item("POItemStatus")) = 50, "<span class='ErrorMessage'>", "")
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strValue &= IIf(Trim(Dataset.Tables(0).Rows(intLoop).Item("CustomerItemRef")) <> "", Trim(Dataset.Tables(0).Rows(intLoop).Item("CustomerItemRef")), IIf(Trim(Dataset.Tables(0).Rows(intLoop).Item("ItemNo")) <> "", Trim(Dataset.Tables(0).Rows(intLoop).Item("ItemNo")), Trim(Dataset.Tables(0).Rows(intLoop).Item("ItemSet"))))
                    Else
                        strValue &= IIf(Trim(Dataset.Tables(0).Rows(intLoop).Item("CustomerItemRef")) <> "", Trim(Dataset.Tables(0).Rows(intLoop).Item("CustomerItemRef")), IIf(Trim(Dataset.Tables(0).Rows(intLoop).Item("ItemNo")) <> "", FrontObject.removeZeros(Dataset.Tables(0).Rows(intLoop).Item("ItemNo"), 2), Trim(Dataset.Tables(0).Rows(intLoop).Item("ItemSet"))))
                    End If
                    If Trim(Dataset.Tables(0).Rows(intLoop).Item("ColorDescr")) <> "" Then
                        strValue &= (" (" & Trim(Dataset.Tables(0).Rows(intLoop).Item("ColorDescr")) & ") ")
                    End If
                    strValue &= IIf(Val(Dataset.Tables(0).Rows(intLoop).Item("POItemStatus")) = 20 Or Val(Dataset.Tables(0).Rows(intLoop).Item("POItemStatus")) = 50, "</span>", "")
                    If InStr(strItemString, strValue) < 1 Then strItemString &= IIf(Trim(strItemString) = "", "", ", ") & strValue
                Next
                ' ---------------------------------------------------------

                ' strAnchorPOEntry = "javascript:CallForm(" & Chr(34) & "Inv" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"


                strAnchorPOEntry = "javascript:jsCallMasterForm(" & Chr(34) & "INVENTRY" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "2" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"


                Response.Write("<tr>")

                '------ Invoice Status --------------------------------------
                strValue = ""

                If Not IsDBNull(dtDtl.Rows(j).Item("PayDt")) Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue)
                ElseIf Not IsDBNull(dtDtl.Rows(j).Item("VesselActETD")) Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.SailedIcon)
                ElseIf Not IsDBNull(dtDtl.Rows(j).Item("VesselETD")) Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.LoadedIcon)
                ElseIf dtDtl.Rows(j).Item("Status") = "50" Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue)
                ElseIf dtDtl.Rows(j).Item("Status") = "20" Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Ready)
                Else '' If dtDtl.Rows(j).Item("Status") = "20" Then
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue)
                End If

                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<img src=' " & strValue & "' /></td>")

                '------------------------------------------------------------

                '------ Comments --------------------------------------------
                'strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "66" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & ")"
                'intAllCommentCount = 0 : intUnreadCommentCount = 0
                'strValue1 = POFxn.GetCommentIcon("66", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                'strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                'Response.Write("<td nowrap align='center' valign='top' class='BorderLeft BorderBottom'>")
                'Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                'Response.Write("</td>")


                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "66" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"
                intAllCommentCount = 0 : intUnreadCommentCount = 0
                strValue1 = POFxn.GetCommentIcon("66", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                Response.Write("<td nowrap align='center' valign='top' class='BorderLeft BorderBottom'>")
                Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                Response.Write("</td>")
                '------------------------------------------------------------

                '------ Enclosures ------------------------------------------
                'strValue = "javascript:CallForm(" & Chr(34) & "ENCL" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "66" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & ")"
                'strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"
                'strValue1 &= IIf(dtDtl.Rows(j).Item("EnclCount") > 0, "icon_saveall.gif", "icon_saveallempty.gif")
                'strValue2 = Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)"
                'Response.Write("<td nowrap align='center' valign='top' class='BorderLeft BorderBottom'>")
                'Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                'Response.Write("</td>")

                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "66" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"
                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"
                strValue1 &= IIf(dtDtl.Rows(j).Item("EnclCount") > 0, "icon_saveall.gif", "icon_saveallempty.gif")
                strValue2 = Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)"
                Response.Write("<td nowrap align='center' valign='top' class='BorderLeft BorderBottom'>")
                Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                Response.Write("</td>")
                '------------------------------------------------------------

                '------ Web Links - Invoice ---------------------------------
                Response.Write("<td nowrap align='center' valign='top' class='BorderLeft BorderBottom'>")
                strValue = FrontObject.GetPartnersURL("71", Trim(dtDtl.Rows(j).Item("CustomerID")), Trim(dtDtl.Rows(j).Item("VendorID")))
                If Trim(strValue) <> "" Then
                    strValue = Replace(Replace(strValue, "##NO##", Trim(dtDtl.Rows(j).Item("InvNo"))), "'", "&#039;")
                    '  strValue = "javascript:CallForm(" & Chr(34) & "WEBLINK" & Chr(34) & "," & Chr(34) & strValue & Chr(34) & ")"

                    strValue = "javascript:OpenFormParamEx(" & Chr(34) & strValue & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"

                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wlink_inv.gif"
                    Response.Write("<img style='CURSOR: pointer' alt='Open Invoice' title='Open Invoice' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' >")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                '------------------------------------------------------------

                '------ Web Links - Packaging -------------------------------
                Response.Write("<td nowrap align='center' valign='top' class='BorderLeft BorderBottom'>")
                strValue = FrontObject.GetPartnersURL("72", Trim(dtDtl.Rows(j).Item("CustomerID")), Trim(dtDtl.Rows(j).Item("VendorID")))
                If Trim(strValue) <> "" Then
                    strValue = Replace(Replace(strValue, "##NO##", Trim(dtDtl.Rows(j).Item("InvNo"))), "'", "&#039;")
                    '   strValue = "javascript:CallForm(" & Chr(34) & "WEBLINK" & Chr(34) & "," & Chr(34) & strValue & Chr(34) & ")"

                    strValue = "javascript:OpenFormParamEx(" & Chr(34) & strValue & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wlink_pck.gif"
                    Response.Write("<img style='CURSOR: pointer' alt='Open Packaging' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' >")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                '------------------------------------------------------------

                ' Inv No
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("InvNo")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Inv Date 
                Response.Write("<td align='Left' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                If Not IsDBNull(dtDtl.Rows(j).Item("InvDt")) Then
                    Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Format(dtDtl.Rows(j).Item("InvDt"), "MMM/d/yyyy") & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Customer
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Customer")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Vendor
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Vendor")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Team LR
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("LR")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' PO No(s)
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(strPOString) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Item(s)
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(strItemString) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Invoice Value
                Response.Write("<td align='right' valign='top' nowrap class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("CurrencyDescr")) & " " & Format(dtDtl.Rows(j).Item("vInvoiceValue"), "##,##0.00") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Port of Loading
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("PortofLoadingDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Port of Discharge
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("PortofDischargeDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' ShipVia
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("ShipViaDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Final Destinaton
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("FinalDestinaton")) & "</a>")
                Response.Write("&nbsp;</td>")

                '------ Delete ----------------------------------------------
                If blnDelete Then
                    Response.Write("<td valign='top' align='center' class='BorderLeft BorderRight BorderBottom'>&nbsp;")
                    If Trim(dtDtl.Rows(j).Item("AWBNo")) = "" And Val(dtDtl.Rows(j).Item("TeamMode")) = 0 Then
                        Response.Write("<input type='checkbox' id='chkRemove_" & j & "' name='chkRemove_" & j & "' value='" & dtDtl.Rows(j).Item("pRowID") & "' />")
                    End If
                    Response.Write("&nbsp;</td>")
                End If
                '------------------------------------------------------------

                Response.Write("</tr>")
            Next
            Response.Write("</table>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtDtl.Rows.Count & "' />")
            '======================================================================================

            '===================================Footer=============================================
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' class='questext2' >")

            Response.Write("&nbsp;<img alt='Open' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue) & "' />&nbsp;Open;&nbsp;")
            Response.Write("&nbsp;<img alt='Ready' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Ready) & "' />&nbsp;Ready;&nbsp;")
            Response.Write("&nbsp;<img alt='Loaded' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.LoadedIcon) & "' />&nbsp;Loaded;&nbsp;")
            Response.Write("&nbsp;<img alt='Sailed-out' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.SailedIcon) & "' />&nbsp;Sailed-out;&nbsp;")
            Response.Write("&nbsp;<img alt='Paid' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue) & "' />&nbsp;Paid;&nbsp;")

            Response.Write("&nbsp;<img alt='Cancel' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) & "' />&nbsp;Cancel;&nbsp;")
            Response.Write("&nbsp;<img alt='Overdue' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassRed) & "' />&nbsp;<span class='ErrorMessage Bold'>Overdue;</span>&nbsp;")
            Response.Write("&nbsp;<img alt='Completed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;Completed;&nbsp;")
            Response.Write("&nbsp;<img alt='Delayed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed) & "' />&nbsp;<span class='ErrorMessage'>Delayed;</span>&nbsp;")

            Response.Write("</td>")
            Response.Write("<td align='right' valign='top' class='questext2'>")
            If blnDelete Then
                Response.Write("<input id='btnRemove' class='InputButtonBorder XXSmall' name='btnRemove' value='Remove' style='width: 60px; height: 20px' type='button' onclick='javascript:BulkAction()'; />")
            End If

            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            '======================================================================================

            ' btnRemove.Visible = blnDelete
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
                strTemp = POFxn.RemoveInvoice(arrCheck(i))
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(Trim(strTemp) = "", 1, 0) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
            Next
            dtDtl = FillData()


        End Sub
        'Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
        '    Dim i As Integer
        '    Dim strTemp, arrCheck() As String

        '    strTemp = Trim(Request("chkRemove"))
        '    If Trim(strTemp) = "" Then Exit Sub
        '    arrCheck = Split(strTemp, ",")

        '    For i = 0 To arrCheck.Length - 1
        '        strTemp = POFxn.RemoveInvoice(arrCheck(i))
        '        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        '            & IIf(Trim(strTemp) = "", 1, 0) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
        '    Next
        '    dtDtl = FillData()
        'End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InvoiceNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('INVOICENAV', InvoiceNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction() {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemove_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemove_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Invoice No.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to  remove selected " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~71~71")) & "(s) ?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
