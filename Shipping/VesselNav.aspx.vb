Namespace BuyerEaseBH

    Partial Class VesselNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtHdr As DataTable
        Public strOptionID, strRemoveStatus, strSearch, strpRowID, strParamString, strParamText, arrParamString(), sValue As String
        Public intDtFormat, intMode, intOpenMode, intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnDelete As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(VesselNav))
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))
            intMode = Request("Mode")
            strParamString = Trim(Request("ParamInfo"))

            If Trim(Request("hdpRowID")) <> "" Then strpRowID = Trim(Request("hdpRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            ' -- Advance Search String -------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
                End If
            Next
            ' --------------------------------------------------------------

            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------

            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") And CommonFxn.User.ContactType < 1

            If Not Page.IsPostBack Then
                FrontObject.FillDropDown(cboEntryMode, "ALL~9|Initial~0|Final~1")
                Buttgo_ServerClick(sender, e)
            End If

            dtHdr = FillData()

            '  btnRemove.Attributes.Add("onclick", "return callCheckSelected('Are you sure to REMOVE the selected Vessels')")
            Me.Title = "Shipment Consolidation"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            ' btnRemove.Visible = blnDelete
            ''If IsNothing(dtHdr) Then If dtHdr.Rows.Count < 1 Then btnRemove.Visible = False
            ' 0 - Vessel View; 1 - PO View; 2 - Item View
            btnView.Value = IIf(CommonFxn.User.UserPreferences.Item("VesselView") = 2, "Vessel View", IIf(CommonFxn.User.UserPreferences.Item("VesselView") = 1, "Item View", "PO View"))
            BuildClientSideScript()
        End Sub
        Protected Sub btnView_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnView.ServerClick
            ' --- Set User Preferences -------------------------------------------------
            FrontObject.SetCollection(CommonFxn.User.UserPreferences, IIf(CommonFxn.User.UserPreferences.Item("VesselView") = 2, 0, IIf(CommonFxn.User.UserPreferences.Item("VesselView") = 1, 2, 1)), "VesselView")
            CommonFxn.ExecuteQuery("Update UserMaster set VesselView = " & CommonFxn.User.UserPreferences.Item("VesselView") & " Where pUserID = '" & CommonFxn.User.ID & "' ")
            ' --------------------------------------------------------------------------

            ' --- Reload Data ----------------------------------------------------------
            dtHdr = FillData()
            ' --------------------------------------------------------------------------
        End Sub
        Private Sub Buttgo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles Buttgo.ServerClick, cboEntryMode.SelectedIndexChanged
            intSelectedPage = 0
        End Sub
#End Region

#Region " Load Data "
        Private Function FillData(Optional ByVal strProcRange As String = "") As DataTable
            Dim strSql, strValue As String

            ' -- Load Header ---------------------------------------------------------------
            strSql = " Select ISNULL(VH.pRowID,'') as pRowID, ISNULL(VH.VesselDescr,'') as VesselDescr, " & _
                " ISNULL(VH.LRTeamID,'') as LRTeamID, ISNULL(shLR.UserName,'') as LRTeamName, " & _
                " ISNULL(VH.ShipViaID,'') as ShipViaID, ISNULL(GMShip.MainDescr,0) as ShipViaDescr, " & _
                " ISNULL(VH.PortLoadingID,'') as PortLoadingID, ISNULL(GMLoad.MainDescr,'') as PortofLoading, " & _
                " ISNULL(VH.PortDischargeID,'') as PortDischargeID, ISNULL(GMDisc.MainDescr,'') as PortofDischarge, " & _
                " VH.ETD, VH.ETA, VH.ActETD, VH.ActETA, " & _
                " ISNULL(VH.Remarks,'') as Remarks, " & _
                " ISNULL((Select Count(*) from VesselAWBDtl Where VesselHdrID = VH.pRowID),0) as AWBCount, " & _
                " ISNULL((Select Count(*) from VesselContainerDtl Where VesselHdrID = VH.pRowID),0) as ContainerCount, " & _
                " ISNULL((Select Sum(NoofCarton) from VesselContainerCartonsDtl vcdtl " & _
                "       Inner join VesselContainerDtl vc on vc.pRowID = vcdtl.vesselContainerRowID " & _
                "       Where vc.VesselHdrID=VH.pRowID),0) as NoOfCartons, " & _
                " ISNULL((Select Sum(ip.ShippedQty) From InvoicePODtl ip " & _
                "       Inner Join InvoiceHdr ih on ih.pRowID = ip.InvHdrID " & _
                " 	    Inner Join VesselAWBDtl va on va.pRowID = ih.AWBNo " & _
                "   	Where va.VesselHdrID = VH.pRowID),0) as NoofPieces, " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '67' And e1.ContextID = VH.pRowID) As EnclCount " & _
                " From VesselHeader VH " & _
                " Left join SubTeamHeader shLR On shLR.pRowID = VH.LRTeamID " & _
                " Left join GenMst GMShip On GMShip.GenID = '175' And GMShip.pGenRowID = VH.ShipViaID " & _
                " Left join GenMst GMLoad On GMLoad.GenID = '177' And GMLoad.pGenRowID = VH.PortLoadingID " & _
                " Left join GenMst GMDisc On GMDisc.GenID = '177' And GMDisc.pGenRowID = VH.PortDischargeID " & _
                " Where 1=1 "

            If CommonFxn.User.ContactType > 0 Then
                ' Final Consolidation
                strValue = " Select va0.VesselHdrID from VesselAWBDtl va0 " & _
                    " Where va0.VesselHdrID = VH.pRowID " & _
                    "       And " & IIf(CommonFxn.User.ContactType = 2, "va0.VendorID", "va0.CustomerID") & _
                    "               = '" & CommonFxn.User.ContactID & "' "

                ' Initial Consolidation
                strValue &= "       UNION                " & _
                    "   Select vi0.VesselHdrID from VesselPOItemDtl vi0 " & _
                    "       Inner Join POItemHdr POItem on POItem.pRowID = vi0.POItemHdrRowID " & _
                    "       Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
                    "       Where vi0.VesselHdrID = VH.pRowID " & _
                    "           And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.VendorID", "POHdr.CustomerID") & _
                    "                       = '" & CommonFxn.User.ContactID & "' "

                strSql &= " And VH.pRowID in (" & strValue & ") "
            End If

            If Trim(strProcRange) <> "" Then strSql &= " And VH.pRowID in (" & strProcRange & ") "

            If cboEntryMode.SelectedValue = 0 Then          ' Inital
                strSql &= " And VH.pRowID not in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                    "           Where AWB.VesselHdrID = VH.pRowID) "
            ElseIf cboEntryMode.SelectedValue = 1 Then      ' Final
                strSql &= " And VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                    "           Where AWB.VesselHdrID = VH.pRowID) "
            End If

            '-- Quick Search ------------------------------------------------------------------------
            If Trim(TxtSearch.Value) <> "" Then
                strSql &= " And (VH.VesselDescr Like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(VH.Remarks,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GMShip.MainDescr,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GMLoad.MainDescr,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(GMDisc.MainDescr,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(shLR.UserName,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' "
                ' '' -- Check Initial Conolidations ------------
                ''strSql &= " Or VH.pRowID in (Select vItem.VesselHdrID From VesselPOItemDtl vItem" & _
                ''    "           Inner Join POItemHdr POItem on POItem.pRowID = vItem.POItemHdrRowID " & _
                ''    "           Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
                ''    "           Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                ''    "           Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                ''    "           Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                ''    "           Left Join SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
                ''    "           Left Join SubTeamHeader shQR on shMR.pRowID = POHdr.QRID " & _
                ''    "           Left Join ItemMst SetItem On SetItem.pRowID = POItem.ItemID " & _
                ''    "           Where vItem.VesselHdrID = VH.pRowID " & _
                ''    "               And ( ISNULL(POHdr.BuyerPONo,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(POHdr.IIPoNo,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(POHdr.pRowID,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(POHdr.pRowID,'') like '" & Replace(FrontObject.PadZeros(Trim(TxtSearch.Value), 3), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(SetItem.ItemNo,'') like '" & Replace(FrontObject.PadZeros(Trim(TxtSearch.Value), 2), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(POItem.CustomerItemRef,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(POItem.ItemSet,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(POItem.VendorItemRef,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(Cust.DisplayName,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(Ven.DisplayName,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(Team.TeamDescr,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(shMR.UserName,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(shQR.UserName,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                ) " & _
                ''    "    ) "
                ' '' --------------------------------------------
                ' '' -- Check AWB Details -----------------------
                ''strSql &= " Or VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                ''    "           Inner join AssoHeader Cust On Cust.pRowID = AWB.CustomerID " & _
                ''    "           Inner join AssoHeader Ven On Ven.pRowID = AWB.VendorID " & _
                ''    "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                ''    "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                ''    "           Inner Join POItemHdr BOSet On BOSet.pRowID = iItem.PoItemHdrID " & _
                ''    "           Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID " & _
                ''    "           Left Join ItemMst SetItem On SetItem.pRowID = BOSet.ItemID " & _
                ''    "           Where AWB.VesselHdrID = VH.pRowID " & _
                ''    "               And ( ISNULL(AWB.AWBNo,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(AWB.HAWBNo,'')  like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(Cust.DisplayName,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(Ven.DisplayName,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(iHdr.InvNo,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(BOHdr.BuyerPONo,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(BOHdr.IIPoNo,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(BOHdr.pRowID,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(BOHdr.pRowID,'') like '" & Replace(FrontObject.PadZeros(Trim(TxtSearch.Value), 3), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(SetItem.ItemNo,'') like '" & Replace(FrontObject.PadZeros(Trim(TxtSearch.Value), 2), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(BOSet.CustomerItemRef,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(BOSet.ItemSet,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(BOSet.VendorItemRef,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                ) " & _
                ''    "    ) "
                ' '' --------------------------------------------
                ' '' -- Check Container Details -----------------
                ''strSql &= " Or VH.pRowID in (Select VCD.VesselHdrID From VesselContainerDtl VCD " & _
                ''    "           Left Join GenMSt GM On GM.GenID = '325' And GM.pGenRowID = VCD.ContainerTypeID " & _
                ''    "           Where VCD.VesselHdrID = VH.pRowID " & _
                ''    "               And ( ISNULL(VCD.ContainerNo,'') like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                    Or ISNULL(GM.MainDescr,'')  like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                ''    "                ) " & _
                ''    "    ) "
                ' '' --------------------------------------------
                strSql &= " ) "
            End If
            '-- End Quick Search --------------------------------------------------------------------

            '-- Advance Search ----------------------------------------------------------------------
            ' -- Period --------------------------------------
            Select Case Val(arrParamString(24))

                Case 21, 22, 23, 24, 98, 99     ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In Store; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 21, "ETD", IIf(Val(arrParamString(24)) = 22, "ETA", IIf(Val(arrParamString(24)) = 23, "ActETD", "ActETA")))))
                    strSql &= " And VH." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, VH." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 25      ' 25 - AWB Date
                    strValue = "AWBDate"
                    strSql &= " And VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                                " Where AWB." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                                " And DateAdd(d, -1, AWB." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " ) "

                Case 26, 27, 28      ' 26 - Invoice Date; 27 - Shipping Date; 28 - EP Copy Receipt Date
                    strValue = IIf(Val(arrParamString(24)) = 26, "InvDt", IIf(Val(arrParamString(24)) = 27, "SBDate", "EPCopyReceiptDate"))
                    strSql &= " And VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                                " Inner Join InvoiceHdr IHdr On IHdr.AWBNo = AWB.pRowID	" & _
                                " Where IHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                                " And DateAdd(d, -1, IHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " ) "

                Case 2      ' 2 - Buyer PO Date
                    strValue = "BuyerPODt"
                    strSql &= " And VH.pRowID in (Select vIt.VesselHdrID From VesselPOItemDtl vIt " & _
                              " Inner Join POItemHdr POItemH on POItemH.pRowID = vIt.POItemHdrRowID " & _
                              " Inner Join POHdr POHdr on POHdr.pRowID  = POItemH.POID " & _
                              " Where POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                              " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " )"

                Case 11, 12, 13, 14, 15, 17, 18
                    If Val(arrParamString(24)) = 18 Then        ' 18 - Shipment Target Date
                        strValue = "ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        strValue = "ISNULL(POItem.ETD,ISNULL(POItem.ExtendedDt,ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt)))"
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        strValue = "ISNULL(POItem.ExtendedDt,ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt))"
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "POItem.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "POItem.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "POItem.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "POItem.DeliveryDt"
                    End If
                    strSql &= " And VH.pRowID in (Select vItem.VesselHdrID From VesselPOItemDtl vItem" & _
                        " Inner Join POItemHdr POItem on POItem.pRowID = vItem.POItemHdrRowID " & _
                        " Where " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " )"
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period --------------------------------

            ' -- Status --------------------------------------
            Select Case Val(arrParamString(26))
                Case 11        ' 11 - Initial
                    strSql &= " And VH.pRowID not in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                        " Where AWB.VesselHdrID = VH.pRowID) " & _
                        " And VH.ActETD is null "

                Case 12        ' 12 - Final
                    strSql &= " And VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                        " Where AWB.VesselHdrID = VH.pRowID) " & _
                        " And VH.ActETD is null "

                Case 13        ' 13 - Sailed Out
                    strSql &= " And VH.ActETD is not null "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Status ------------------------------

            ' -- Search ------------------------------------
            If Trim(arrParamString(43)) <> "" Then
                strValue = Trim(arrParamString(43))
                Select Case Val(arrParamString(27))

                    Case 31     'Vessel
                        strSql &= " And (VH.VesselDescr Like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(VH.Remarks,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GMShip.MainDescr,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GMLoad.MainDescr,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GMDisc.MainDescr,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(shLR.UserName,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " ) "

                    Case 11             ' 11 - PO
                        strSql &= " And VH.pRowID in (Select vIt.VesselHdrID From VesselPOItemDtl vIt " & _
                            " Inner Join POItemHdr POItemH on POItemH.pRowID = vIt.POItemHdrRowID " & _
                            " Inner Join POHdr POHdr on POHdr.pRowID  = POItemH.POID " & _
                            " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                            " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                            " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                            " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                            " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                            " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                            " Where vIt.VesselHdrID = VH.pRowID " & _
                            " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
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
                            "   ) " & _
                            " ) "

                    Case 21     'Item
                        strSql &= " And VH.pRowID in (Select vIt.VesselHdrID From VesselPOItemDtl vIt " & _
                            " Inner Join POItemHdr POItemH on POItemH.pRowID = vIt.POItemHdrRowID " & _
                            " Where vIt.VesselHdrID = VH.pRowID " & _
                            " And (POItemH.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemH.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemH.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemH.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemH.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                            "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           Where POItemDtl.POItemHdrID = POItemH.pRowID " & _
                            "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "           ) " & _
                            "   ) " & _
                            " ) "

                    Case 22     'Voyage
                        strSql &= " And ( ISNULL(GMShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GMShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GMLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GMLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GMDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GMDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 32     'AWB/BL No
                        strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID " & _
                            "   From VesselAWBDtl AWB2 " & _
                            "   Where AWB2.VesselHdrID = VH.pRowID " & _
                            "   And ISNULL(AWB2.AWBNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                    Case 33     'HAWB No
                        strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID " & _
                            "   From VesselAWBDtl AWB2 " & _
                            "   Where AWB2.VesselHdrID = VH.pRowID " & _
                            "   And ISNULL(AWB2.HAWBNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                    Case 34     'Invoice
                        strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID From VesselAWBDtl AWB2 " & _
                            "   Inner Join InvoiceHdr InvHdr On InvHdr.AWBNo = AWB2.pRowID	" & _
                            "   Left Join AssoHeader Cust On Cust.pRowID = InvHdr.CustomerID " & _
                            "   Left Join AssoHeader Ven On Ven.pRowID = InvHdr.VendorID " & _
                            "   Left Join SubTeamHeader lrST on lrST.pRowID = InvHdr.LRID " & _
                            "   Left Join GenMst GenL On GenL.pGenRowID = InvHdr.PortofLoading " & _
                            "   Left Join GenMst GenD On GenD.pGenRowID = InvHdr.PortofDischarge " & _
                            "   Left join GenMst gd On gd.pGenRowID = InvHdr.ShipVia " & _
                            "   Where AWB2.VesselHdrID = VH.pRowID " & _
                            "   And ( InvHdr.InvNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   Or Cust.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   Or Ven.DisplayName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   Or lrST.UserName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   Or InvHdr.PreCarrigeBy Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   Or InvHdr.PlaceReceipt Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   Or GenL.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   Or GenD.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   Or gd.MainDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   Or InvHdr.FinalDestinaton Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "    ) " & _
                            " ) "

                    Case 35     'Shipping No
                        strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID From VesselAWBDtl AWB2 " & _
                            "   Inner Join InvoiceHdr InvHdr On InvHdr.AWBNo = AWB2.pRowID	" & _
                            "   Where AWB2.VesselHdrID = VH.pRowID " & _
                            "   And ISNULL(InvHdr.SBNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                    Case 36     'Container No
                        strSql &= " And VH.pRowID in (Select Con1.VesselHdrID " & _
                            "   From VesselContainerDtl Con1 " & _
                            "   Where Con1.VesselHdrID = VH.pRowID " & _
                            "   And ISNULL(Con1.ContainerNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                    Case 12     'Customer
                        strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID " & _
                            "   From VesselAWBDtl AWB2 " & _
                            "   Inner Join AssoHeader AssH " & _
                            "       On AssH.pRowID = AWB2.CustomerID " & _
                            "   Where AWB2.VesselHdrID = VH.pRowID " & _
                            "   And ISNULL(AssH.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                    Case 13     'Vendor
                        strSql &= " And VH.pRowID in (Select AWB2.VesselHdrID " & _
                            "   From VesselAWBDtl AWB2 " & _
                            "   Inner Join AssoHeader AssH " & _
                            "       On AssH.pRowID = AWB2.vendorID " & _
                            "   Where AWB2.VesselHdrID = VH.pRowID " & _
                            "   And ISNULL(AssH.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                    Case Else   ' ALL
                        strSql &= " And (VH.VesselDescr Like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(VH.Remarks,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GMShip.MainDescr,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GMLoad.MainDescr,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GMDisc.MainDescr,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(shLR.UserName,'') like '" & Replace(Trim(strValue), "'", "''") & "%' "
                        ' -- Check Initial Conolidations ------------
                        strSql &= " Or VH.pRowID in (Select vItem.VesselHdrID From VesselPOItemDtl vItem" & _
                            "           Inner Join POItemHdr POItem on POItem.pRowID = vItem.POItemHdrRowID " & _
                            "           Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
                            "           Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                            "           Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                            "           Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                            "           Left Join SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
                            "           Left Join SubTeamHeader shQR on shMR.pRowID = POHdr.QRID " & _
                            "           Left Join ItemMst SetItem On SetItem.pRowID = POItem.ItemID " & _
                            "           Where vItem.VesselHdrID = VH.pRowID " & _
                            "               And ( ISNULL(POHdr.BuyerPONo,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(POHdr.IIPoNo,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(POHdr.pRowID,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(POHdr.pRowID,'') like '" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            "                    Or ISNULL(SetItem.ItemNo,'') like '" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                    Or ISNULL(POItem.CustomerItemRef,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(POItem.ItemSet,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(POItem.VendorItemRef,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(Cust.DisplayName,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(Ven.DisplayName,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(Team.TeamDescr,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(shMR.UserName,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(shQR.UserName,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                ) " & _
                            "    ) "
                        ' --------------------------------------------
                        ' -- Check AWB Details -----------------------
                        strSql &= " Or VH.pRowID in (Select AWB.VesselHdrID From VesselAWBDtl AWB " & _
                            "           Inner join AssoHeader Cust On Cust.pRowID = AWB.CustomerID " & _
                            "           Inner join AssoHeader Ven On Ven.pRowID = AWB.VendorID " & _
                            "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                            "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                            "           Inner Join POItemHdr BOSet On BOSet.pRowID = iItem.PoItemHdrID " & _
                            "           Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID " & _
                            "           Left Join ItemMst SetItem On SetItem.pRowID = BOSet.ItemID " & _
                            "           Where AWB.VesselHdrID = VH.pRowID " & _
                            "               And ( ISNULL(AWB.AWBNo,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(AWB.HAWBNo,'')  like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(Cust.DisplayName,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(Ven.DisplayName,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(iHdr.InvNo,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(BOHdr.BuyerPONo,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(BOHdr.IIPoNo,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(BOHdr.pRowID,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(BOHdr.pRowID,'') like '" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            "                    Or ISNULL(SetItem.ItemNo,'') like '" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                    Or ISNULL(BOSet.CustomerItemRef,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(BOSet.ItemSet,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(BOSet.VendorItemRef,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                ) " & _
                            "    ) "
                        ' --------------------------------------------
                        ' -- Check Container Details -----------------
                        strSql &= " Or VH.pRowID in (Select VCD.VesselHdrID From VesselContainerDtl VCD " & _
                            "           Left Join GenMSt GM On GM.GenID = '325' And GM.pGenRowID = VCD.ContainerTypeID " & _
                            "           Where VCD.VesselHdrID = VH.pRowID " & _
                            "               And ( ISNULL(VCD.ContainerNo,'') like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                    Or ISNULL(GM.MainDescr,'')  like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                ) " & _
                            "    ) "
                        ' --------------------------------------------
                        strSql &= " ) "
                End Select
            End If
            ' -- End Search --------------------------------

            ' Comments
            Select Case Val(arrParamString(28))
                Case 1        ' Have comments unread
                    strSql &= " And (Select Count(*) from Comment c1 " & _
                        "               Where c1.ContextType = '67' And c1.ContextID = VH.pRowID " & _
                        "                       /* Comment Not Read by User */ " & _
                        "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                                Where cl1.CommentHdrID = c1.pRowID " & _
                        "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                        "           ) > 0 "
                Case 2        ' Have comments
                    strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                        " Where c1.ContextType = '67' And c1.ContextID = VH.pRowID) > 0 "
                Case Else        'All
                    ' - DO Nothing
            End Select
            '--------------------------------------------------------------------------------------

            ' -- Selection Criteria ---------------------------------------------------------------
            ' Customer, Vendor
            If Trim(arrParamString(81)) <> "" Or Trim(arrParamString(82)) <> "" Then
                ' Final Consolidation
                strValue = " Select va0.VesselHdrID from VesselAWBDtl va0 " & _
                    " Where va0.VesselHdrID = VH.pRowID " & _
                    "       And " & IIf(CommonFxn.User.ContactType = 2, "va0.VendorID", "va0.CustomerID") & _
                    "               = '" & CommonFxn.User.ContactID & "' "
                If Trim(arrParamString(81)) <> "" Then strValue &= " And va0.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ") ") & " "
                If Trim(arrParamString(82)) <> "" Then strValue &= " And va0.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ") ") & " "

                ' Initial Consolidation
                strValue &= "       UNION                " & _
                    "   Select vi0.VesselHdrID from VesselPOItemDtl vi0 " & _
                    "       Inner Join POItemHdr POItem on POItem.pRowID = vi0.POItemHdrRowID " & _
                    "       Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
                    "       Where vi0.VesselHdrID = VH.pRowID "
                If Trim(arrParamString(81)) <> "" Then strValue &= " And (Case When Convert(int, POHdr.POType) < 50 Then ISNULL(POHdr.CustomerID,'') Else ISNULL(POHdr.CompanyID,'') End) " & _
                    " " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ") ") & " "
                If Trim(arrParamString(82)) <> "" Then strValue &= " And (Case When Convert(int, POHdr.POType) < 20 Or Convert(int, POHdr.POType) > 50 Then ISNULL(POHdr.VendorID,'') Else ISNULL(POHdr.CompanyID,'') End) " & _
                    " " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ") ") & " "

                strSql &= " And VH.pRowID in (" & strValue & ") "
            End If

            'L R
            If Trim(arrParamString(83)) <> "" Then strSql &= " And VH.LRTeamID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")

            'Ship Via
            If Trim(arrParamString(84)) <> "" Then strSql &= " And VH.ShipViaID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")

            'Port of Loading
            If Trim(arrParamString(85)) <> "" Then strSql &= " And VH.PortLoadingID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ")")

            'Port of Discharge
            If Trim(arrParamString(86)) <> "" Then strSql &= " And VH.PortDischargeID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")

            'Container Type
            If Trim(arrParamString(87)) <> "" Then strSql &= " And VH.pRowID in (Select Con.VesselHdrID " & _
                    " From VesselContainerDtl Con " & _
                    " Where Con.ContainerTypeID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & " ) "
            ' -- End - Selection Criteria ------------------

            '-- End Advance Search ------------------------------------------------------------------
            strSql &= " Order by ETD desc "

            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)
            ' ------------------------------------------------------------------------------

            ' --- To Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Function
        Public Sub FillGrid()

            If IsNothing(dtHdr) Then Exit Sub

            '' ======== Put Column Header ================================================
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            Response.Write("<td colspan='4' class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Vessel</td>")
            Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Ship Via</td>")
            Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Port of<br />Loading</td>")
            Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Port of<br />Discharge</td>")
            Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>ETA</td>")
            Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>ETD</td>")
            Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Sailed Out</td>")
            Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>LR</td>")
            If CommonFxn.User.UserPreferences.Item("VesselView") > 0 Then       ' PO View
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Customer</td>")
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Exporter</td>")
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>MR</td>")
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>PO<br />No.</td>")
                If CommonFxn.User.UserPreferences.Item("VesselView") > 1 Then       ' PO Item View
                    Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Item<br />Reference</td>")
                    Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Shipped<br />Quantity</td>")
                End If
            Else                                                                ' Consolidated View
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>No. of<br />AWBs/BLs</td>")
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>No. of<br />Container</td>")
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>No. of<br />Cartons</td>")
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>No. of<br />Pieces</td>")

            End If

            '  Remove
            Response.Write("<td class='silver BorderRightSilver BorderTopSilver Bold XXSmall' align='center' valign='middle'>&nbsp;Select&nbsp;")
            If blnDelete And dtHdr.Rows.Count > 1 Then
                Response.Write("<br />&nbsp;<input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkname','chk',this.checked,'hdCheckBoxCount',true) />&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            '' ===========================================================================

            Dim i, intEntryMode, intStartRow, intPOLoop, intPOCount, intAllCommentCount, intUnreadCommentCount As Integer
            Dim strValue, strValue1, strValue2, strStatus, strAnchorString As String
            Dim blnPrintPO As Boolean
            Dim dtPODtl As DataTable

            '' ======== Put Details ======================================================
            intStartRow = (intSelectedPage * intPageSize)
            For i = intStartRow To dtHdr.Rows.Count - 1
                If i >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                ' --- Set Variables ------------------------------------------------------
                If Not IsDBNull(dtHdr.Rows(i).Item("ActETD")) Then
                    strStatus = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.SailedIcon)
                    intEntryMode = 1
                Else
                    intEntryMode = IIf(dtHdr.Rows(i).Item("AWBCount") > 0, 1, 0)
                    strStatus = IIf(dtHdr.Rows(i).Item("AWBCount") > 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.LoadedIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass))
                End If
                'strAnchorString = "javascript:OpenDetails(" & Chr(34) & dtHdr.Rows(i).Item("pRowID") & Chr(34) & ",2, " & Chr(34) & intEntryMode & Chr(34) & ")"
                strAnchorString = "javascript:OpenFormParamEx(" & Chr(34) & "VesselEntry.aspx" & Chr(34) & "," & Chr(34) & "OptionID=" & strOptionID & "&EntryMode=" & intEntryMode & "&pRowID=" & dtHdr.Rows(i).Item("pRowID") & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ");"
                ' ------------------------------------------------------------------------

                ' --- Get PO Coulmns Value-----------------------------------------------
                dtPODtl = GetPOinVessel(dtHdr.Rows(i).Item("pRowID"), dtHdr.Rows(i).Item("AWBCount") > 0)
                intPOCount = 1
                If Not IsNothing(dtPODtl) Then If dtPODtl.Rows.Count > 0 Then intPOCount = dtPODtl.Rows.Count
                ' ------------------------------------------------------------------------

                For intPOLoop = 0 To intPOCount - 1
                    Response.Write("<tr>")

                    If intPOLoop = 0 Then
                        ' Status
                        Response.Write("<td  rowspan='" & intPOCount & "' width='1%' nowrap align='center' valign=top class='BorderLeft BorderRight BorderTopSilver'>")
                        Response.Write("<img  src='" & strStatus & "' />")
                        Response.Write("</td>")

                        ' Comment
                        ' strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(i).Item("pRowID")) & Chr(34) & "," & Chr(34) & "67" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(i).Item("pRowID"), 3) & Chr(34) & ")"

                        strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(i).Item("pRowID")) & Chr(34) & "," & Chr(34) & "67" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(i).Item("pRowID"), 3) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"
                        intAllCommentCount = 0 : intUnreadCommentCount = 0
                        strValue1 = POFxn.GetCommentIcon("67", Trim(dtHdr.Rows(i).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                        strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                        Response.Write("<td rowspan='" & intPOCount & "' nowrap align='center' valign='top' class='BorderRight BorderTopSilver'>")
                        Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                        Response.Write("</td>")

                        ' Enclosures
                        ' strValue = "javascript:CallForm(" & Chr(34) & "ENCL" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(i).Item("pRowID")) & Chr(34) & "," & Chr(34) & "67" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(i).Item("pRowID"), 3) & Chr(34) & ")"

                        strValue = "javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(i).Item("pRowID")) & Chr(34) & "," & Chr(34) & "67" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(i).Item("pRowID"), 3) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"
                        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"
                        If dtHdr.Rows(i).Item("EnclCount") > 0 Then
                            strValue1 &= "icon_saveall.gif"
                        Else
                            strValue1 &= "icon_saveallempty.gif"
                        End If
                        Response.Write("<td rowspan='" & intPOCount & "' nowrap align='center' valign='top' class='BorderRight BorderTopSilver'>")
                        strValue2 = Format(dtHdr.Rows(i).Item("EnclCount"), "0") & " Enclosure(s)"
                        Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                        Response.Write("</td>")

                        ' Vessel
                        Response.Write("<td rowspan='" & intPOCount & "' align=left valign=top class='BorderRight BorderTopSilver'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Replace(Trim(dtHdr.Rows(i).Item("VesselDescr")), "'", "&#39;") & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' ShipMode
                        Response.Write("<td rowspan='" & intPOCount & "' align=left valign=top class='BorderRight BorderTopSilver'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Replace(Trim(dtHdr.Rows(i).Item("ShipViaDescr")), "'", "&#39;") & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Port of Loading
                        Response.Write("<td rowspan='" & intPOCount & "' align=left valign=top class='BorderRight BorderTopSilver'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Replace(Trim(dtHdr.Rows(i).Item("PortofLoading")), "'", "&#39;") & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Port of Discharge
                        Response.Write("<td rowspan='" & intPOCount & "' align=left valign=top class='BorderRight BorderTopSilver'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Replace(Trim(dtHdr.Rows(i).Item("PortofDischarge")), "'", "&#39;") & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' ETA
                        Response.Write("<td rowspan='" & intPOCount & "' nowrap align=left valign=top class='BorderRight BorderTopSilver'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(i).Item("ETA"), intDtFormat, True) & "</a>&nbsp;")
                        Response.Write("&nbsp;</td>")

                        ' ETD
                        Response.Write("<td rowspan='" & intPOCount & "' nowrap align=left valign=top class='BorderRight BorderTopSilver'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(i).Item("ETD"), intDtFormat, True) & "</a>&nbsp;")
                        Response.Write("&nbsp;</td>")

                        ' Sailed Out
                        Response.Write("<td rowspan='" & intPOCount & "' nowrap align=left valign=top class='BorderRight BorderTopSilver'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(i).Item("ActETD"), intDtFormat, True) & "</a>&nbsp;")
                        Response.Write("&nbsp;</td>")

                        ' LR
                        Response.Write("<td rowspan='" & intPOCount & "' align=left valign=top class='BorderRight BorderTopSilver'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Replace(Trim(dtHdr.Rows(i).Item("LRTeamName")), "'", "&#39;") & "</a>")
                        Response.Write("&nbsp;</td>")

                        If CommonFxn.User.UserPreferences.Item("VesselView") = 0 Then
                            ' No. of AWB/BL
                            Response.Write("<td rowspan='" & intPOCount & "' nowrap align=center valign=top class='BorderRight BorderTopSilver'>&nbsp;")
                            Response.Write("<a class='questions' href='" & strAnchorString & "'>" & dtHdr.Rows(i).Item("AWBCount") & "</a>")
                            Response.Write("&nbsp;</td>")

                            ' No. of Container
                            Response.Write("<td rowspan='" & intPOCount & "' nowrap align=center valign=top class='BorderRight BorderTopSilver'>&nbsp;")
                            Response.Write("<a class='questions' href='" & strAnchorString & "'>" & dtHdr.Rows(i).Item("ContainerCount") & "</a>")
                            Response.Write("&nbsp;</td>")

                            ' No. of Cartons
                            Response.Write("<td rowspan='" & intPOCount & "' nowrap align=center valign=top class='BorderRight BorderTopSilver'>&nbsp;")
                            Response.Write("<a class='questions' href='" & strAnchorString & "'>" & dtHdr.Rows(i).Item("NoOfCartons") & "</a>")
                            Response.Write("&nbsp;</td>")

                            ' No. of Pieces
                            Response.Write("<td rowspan='" & intPOCount & "' nowrap align=center valign=top class='BorderRight BorderTopSilver'>&nbsp;")
                            Response.Write("<a class='questions' href='" & strAnchorString & "'>" & IIf(dtHdr.Rows(i).Item("NoofPieces") = 0, 0, Format(dtHdr.Rows(i).Item("NoofPieces"), "##,###.##")) & "&nbsp;</a>")
                            Response.Write("&nbsp;</td>")

                        End If
                    End If

                    If CommonFxn.User.UserPreferences.Item("VesselView") > 0 And Not IsNothing(dtPODtl) Then
                        blnPrintPO = False
                        If Not IsNothing(dtPODtl) Then If intPOLoop < dtPODtl.Rows.Count Then blnPrintPO = True
                        ' Customer
                        Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(intPOLoop = 0, "BorderTopSilver", "BorderTop") & "'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>")
                        If blnPrintPO Then Response.Write(Replace(Trim(dtPODtl.Rows(intPOLoop).Item("Customer")), "'", "&#39;"))
                        Response.Write("</a>&nbsp;</td>")

                        ' Vendor
                        Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(intPOLoop = 0, "BorderTopSilver", "BorderTop") & "'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>")
                        If blnPrintPO Then Response.Write(Replace(Trim(dtPODtl.Rows(intPOLoop).Item("Vendor")), "'", "&#39;"))
                        Response.Write("</a>&nbsp;</td>")

                        ' MR
                        Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(intPOLoop = 0, "BorderTopSilver", "BorderTop") & "'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>")
                        If blnPrintPO Then Response.Write(Replace(Trim(dtPODtl.Rows(intPOLoop).Item("MRName")), "'", "&#39;"))
                        Response.Write("</a>&nbsp;</td>")

                        ' Buyer PO No.
                        Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(intPOLoop = 0, "BorderTopSilver", "BorderTop") & "'>")
                        Response.Write("<a class='questions' href='" & strAnchorString & "'>")
                        If blnPrintPO Then Response.Write(IIf(Trim(dtPODtl.Rows(intPOLoop).Item("BuyerPONo")) = "", FrontObject.removeZeros(Trim(dtPODtl.Rows(intPOLoop).Item("IIPNo")), 3), Replace(Trim(dtPODtl.Rows(intPOLoop).Item("BuyerPONo")), "'", "&#39;")))
                        Response.Write("</a>&nbsp;</td>")

                        If CommonFxn.User.UserPreferences.Item("VesselView") > 1 Then
                            ' Item Ref
                            Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(intPOLoop = 0, "BorderTopSilver", "BorderTop") & "'>")
                            Response.Write("<a class='questions' href='" & strAnchorString & "'>")
                            If blnPrintPO Then Response.Write(IIf(Trim(dtPODtl.Rows(intPOLoop).Item("CustomerRef")) = "", FrontObject.removeZeros(Trim(dtPODtl.Rows(intPOLoop).Item("ItemNo")), 2), Replace(Trim(dtPODtl.Rows(intPOLoop).Item("CustomerRef")), "'", "&#39;")))
                            Response.Write("</a>&nbsp;</td>")

                            ' Invoice Quantity
                            Response.Write("<td align='right' valign='top' nowrap class='BorderRight " & IIf(intPOLoop = 0, "BorderTopSilver", "BorderTop") & "'>")
                            Response.Write("<a class='questions' href='" & strAnchorString & "'>")
                            If blnPrintPO Then Response.Write(Format(dtPODtl.Rows(intPOLoop).Item("ItemQty"), "##,##0.##"))
                            Response.Write("</a>&nbsp;</td>")
                        End If
                    End If

                    ' Remove Checkbox
                    If intPOLoop = 0 Then
                        Response.Write("<td rowspan='" & intPOCount & "' valign=top align=center class='BorderRightSilver BorderTopSilver'>&nbsp;")
                        If blnDelete And IsDBNull(dtHdr.Rows(i).Item("ActETD")) Then
                            Response.Write("<input type='checkbox' id='chkname_" & i & "' name='chkname_" & i & "' value='" & dtHdr.Rows(i).Item("pRowID") & "|" & Replace(dtHdr.Rows(i).Item("VesselDescr"), "'", "&#39;") & "|" & intEntryMode & "' />")
                        End If
                        Response.Write("&nbsp;</td>")
                    End If

                    Response.Write("</tr>")
                Next

            Next
            '--------------------------------------------------------------------------------------------------
            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (11 + IIf(CommonFxn.User.UserPreferences.Item("VesselView") = 2, 7, IIf(CommonFxn.User.UserPreferences.Item("VesselView") = 1, 5, 5))) & "'>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtHdr.Rows.Count & "' />")
            Response.Write("</td></tr>")
            Response.Write("</table>")

        End Sub
        Private Function GetPOinVessel(ByVal strVesselID As String, ByVal blnIsFinal As Boolean) As DataTable
            Dim strQry, strSelect, strGroupBy As String

            If CommonFxn.User.UserPreferences.Item("VesselView") < 1 Then Return Nothing

            strSelect = "" : strGroupBy = ""

            If Not blnIsFinal Then     ' Initial
                If CommonFxn.User.UserPreferences.Item("VesselView") > 1 Then
                    strSelect = "ISNULL(POIH.CustomerItemRef,'') As CustomerRef, ISNULL(Itm.ItemNo,'') As ItemNo, SUM(ISNULL(POIH.Qty,0)) as ItemQty, "
                    strGroupBy = "ISNULL(POIH.CustomerItemRef,''), ISNULL(Itm.ItemNo,''), "
                End If
                strQry = " Select ISNULL(AC.DisplayName, '') as Customer, " & _
                   " ISNULL(AV.DisplayName,'') as Vendor, ISNULL(shMr.UserName,'') as MRName, " & _
                   " " & strSelect & " " & _
                   " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) as BuyerPONo, " & _
                   " POHdr.pRowID as IIPNo " & _
                   " From POItemHdr  POIH " & _
                   " Inner Join POHdr POHdr on POHdr.pRowID=POIH.POID " & _
                   " Inner Join VesselPOItemDtl VA on va.POItemHdrRowID=POIH.pRowID " & _
                   " Left join ItemMst Itm On Itm.pRowID = POIH.ItemID  " & _
                   " Left Join AssoHeader AC on Ac.pRowID=PoHdr.CustomerID " & _
                   " Left Join AssoHeader AV on AV.pRowID=PoHdr.VendorID " & _
                   " Left join SubTeamHeader shMR On shMR.pRowID = POHdr.MRTeam" & _
                   " where va.VesselHdrID ='" & Trim(strVesselID) & "' "
                If CommonFxn.User.ContactType = 1 Then          ' Customer
                    strQry &= " And POHdr.CustomerID = '" & Trim(CommonFxn.User.ContactID) & "' "
                    ' If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And POHdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
                ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                    strQry &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
                    ' If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And POHdr.MerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
                End If
                strQry &= " Group by ISNULL(AC.DisplayName, ''), ISNULL(AV.DisplayName,''), ISNULL(shMr.UserName,''), " & _
                   " " & strGroupBy & " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END), POHdr.pRowID " & _
                   " Order by Customer, Vendor, BuyerPONo, POHdr.pRowID "
            Else                                                ' Final
                If CommonFxn.User.UserPreferences.Item("VesselView") > 1 Then
                    strSelect = "ISNULL(POIH.CustomerItemRef,'') As CustomerRef, ISNULL(Itm.ItemNo,'') As ItemNo, SUM(ISNULL(INVPO.ShippedQty,0)) as ItemQty, "
                    strGroupBy = "ISNULL(POIH.CustomerItemRef,''), ISNULL(Itm.ItemNo,''), "
                End If
                strQry = " Select ISNULL(AC.DisplayName,'') as Customer," & _
                   " ISNULL(AV.DisplayName,'') as Vendor, ISNULL(shMr.UserName,'') as MRName, " & _
                   " " & strSelect & " " & _
                   " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) as BuyerPONo, " & _
                   " POHdr.pRowID as IIPNo " & _
                   " From POItemHdr  POIH " & _
                   " Inner Join POHdr POHdr on POHdr.pRowID=POIH.POID " & _
                   " Inner Join InvoicePODtl INVPO on INVPO.POItemHdrID=POIH.pRowID " & _
                   " Inner Join InvoiceHdr IH on IH.pRowID = INVPO.InvHdrID  	    " & _
                   " Inner Join VesselAWBDtl VA on VA.pRowID = IH.AWBNo    	 " & _
                   " Left join ItemMst Itm On Itm.pRowID = POIH.ItemID  " & _
                   " Left Join AssoHeader AC on Ac.pRowID=IH.CustomerID " & _
                   " Left Join AssoHeader AV on AV.pRowID=IH.VendorID " & _
                   " Left join SubTeamHeader shMR On shMR.pRowID = POHdr.MRTeam" & _
                   " Where va.VesselHdrID ='" & Trim(strVesselID) & "' "
                If CommonFxn.User.ContactType = 1 Then          ' Customer
                    strQry &= " And POHdr.CustomerID = '" & Trim(CommonFxn.User.ContactID) & "' "
                    ' If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And POHdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
                ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                    strQry &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
                    ' If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And POHdr.MerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
                End If
                strQry &= " Group by ISNULL(AC.DisplayName, ''), ISNULL(AV.DisplayName,''), ISNULL(shMr.UserName,''), " & _
                   " " & strGroupBy & " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END), POHdr.pRowID " & _
                   " Order by Customer, Vendor, BuyerPONo, POHdr.pRowID "
            End If

            Dataset = CommonFxn.GetData(strQry)
            Return Dataset.Tables(0)
        End Function
        'Private Function GetVesselDetails(ByVal strVesselHdrID As String) As Collection
        '    Dim strQry As String

        '    ' --- Load Initial Consolidation Details ----------------------------------
        '    strQry = " Select POHdr.pRowID As PORowID, POHdr.BuyerPONo, POHdr.IIPoNo, " & _
        '        " POHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
        '        " ISNULL(POHdr.DeptID,'') As DeptID, ISNULL(gdDept.MainDescr,'') as Department, " & _
        '        " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as Buyer, " & _
        '        " ISNULL(POHdr.ShipTo,'') As ShipTo, ISNULL(AssoAddShip.DisplayName,'') as ShipToDescr, " & _
        '        " ISNULL(POHdr.BillTo,'') As BillTo, ISNULL(AssoAddBill.DisplayName,'') as BillToDescr, " & _
        '        " POHdr.VendorID,  ISNULL(Ven.DisplayName,'') as Vendor, " & _
        '        " ISNULL(POHdr.MerchID,'') As MerchID, ISNULL(Mer.DisplayName,'') as VendorContact, " & _
        '        " POItem.Qty As OrderQty, ISNULL(POItem.ItemID,'') As ItemID, ISNULL(Itm.ItemNo,'') As ItemNo, POItem.CustomerItemRef, POItem.ItemSet, " & _
        '        " POItem.DeliveryDt, POItem.ConfirmDelDt, POItem.ExFactory, " & _
        '        " ISNULL(POItem.ShipModeID,'') As ShipModeID, ISNULL(gdShip.MainDescr,'') as ShipModeDescr, " & _
        '        " ISNULL(POItem.PortofLoadingID,'') As PortofLoadingID, ISNULL(gdLoad.MainDescr,'') as PortofLoadingDescr, " & _
        '        " ISNULL(POItem.PortofDischargeID,'') As PortofDischargeID, ISNULL(gdDisc.MainDescr,'') as PortofDischargeDescr, " & _
        '        " ISNULL((Select SUM(n1.ShippedQty) From VesselPOItemDtl n1 " & _
        '        "           Where n1.POItemHdrRowID = POHdr.pRowID  And n1.VesselHdrID <> vItem.VesselHdrID ),0) as PlannedTD, " & _
        '        " 0 As removeFlag " & _
        '        " From VesselPOItemDtl vItem " & _
        '        " Inner Join POItemHdr POItem on POItem.pRowID = vItem.POItemHdrRowID " & _
        '        " Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
        '        " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
        '        " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
        '        " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
        '        " Left Join SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
        '        " Left Join SubTeamHeader shQR on shMR.pRowID = POHdr.QRID " & _
        '        " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
        '        " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
        '        " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = POHdr.ShipTo " & _
        '        " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = POHdr.BillTo " & _
        '        " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
        '        " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
        '        " Left Join ItemMst Itm On Itm.pRowID = POItem.ItemID " & _
        '        " Left join GenMst gdShip On gdShip.pGenRowID = POItem.ShipModeID " & _
        '        " Left join GenMst gdLoad On gdLoad.pGenRowID = POItem.PortofLoadingID " & _
        '        " Left join GenMst gdDisc On gdDisc.pGenRowID = POItem.PortofDischargeID " & _
        '        " Where vItem.VesselHdrID = '" & strpRowID & "' "

        '    ' --- Load BL / AWB Details -----------------------------------------------
        '    strQry &= "         " & Chr(253) & "            " & _
        '        " Select ISNULL(AWB.pRowID,'') as pRowID, " & _
        '        " ISNULL(AWB.AWBNo,'') as AWBNo, AWB.AWBDate, " & _
        '        " ISNULL(AWB.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayNAme,'') as CustomerDescr, " & _
        '        " ISNULL(AWB.VendorID,'') as VendorID, ISNULL(Ven.DisplayName,'') as VendorDescr, " & _
        '        " ISNULL(AWB.AWBCarton,0) as AWBCarton, ISNULL(AWB.AWBVolume,0) as AWBCBM, " & _
        '        " ISNULL(AWB.AWBGrossWt,0) as AWBGrossWt, 0 as RemoveFlag " & _
        '        " From  VesselAWBDtl AWB " & _
        '        " Left join AssoHeader Cust On Cust.pRowID = AWB.CustomerID " & _
        '        " Left join AssoHeader Ven On Ven.pRowID = AWB.VendorID " & _
        '        " Where VesselHdrID = '" & strpRowID & "' "

        '    ' --- Load Container Details ----------------------------------------------
        '    strQry &= "         " & Chr(253) & "            " & _
        '        " Select ISNULL(VCD.pRowID,'') as pRowID, " & _
        '        " ISNULL(VCD.VesselHdrID,'') as VesselHdrID, " & _
        '        " ISNULL(VCD.ContainerNo,'') as ContainerNo, " & _
        '        " ISNULL(VCD.ContainerTypeID,'') as ContainerTypeID, " & _
        '        " ISNULL(GM.MainDescr,'') as ConTypeDescr, " & _
        '        " ISNULL(GM.Abbrv,0) as CBM, ISNULL(GM.numVal1,0) as Weight, " & _
        '        " ISNULL((Select SUM(NoofCarton) from VesselContainerCartonsDtl " & _
        '        "       Where VesselContainerRowID = VCD.pRowID),0) as LoadedCartons, " & _
        '        " 0 as RemoveFlag " & _
        '        " From VesselContainerDtl VCD " & _
        '        " Left Join GenMSt GM On GM.GenID = '325' And GM.pGenRowID = VCD.ContainerTypeID " & _
        '        " Where VCD.VesselHdrID = '" & strpRowID & "' "
        '    Dataset = CommonFxn.GetData(strQry)
        '    'dtItemDtl = Dataset.Tables(0)
        '    'dtAWBDtl = Dataset.Tables(1)
        '    'dtContDtl = Dataset.Tables(2)
        '    ' ================================================================================================== 

        'End Function
#End Region

#Region " Delete Vessel "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i As Int16
            Dim arrCheck(), arrChk() As String
            Dim blnDeleted As Boolean
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
      
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If arrChk.Length < 3 Then ReDim Preserve arrChk(2)
                blnDeleted = POFxn.RemoveVessel(arrChk(0), IIf(Val(arrChk(2)) < 1, "True", "False"))
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                            & IIf(blnDeleted, 1, 0) & "`" & Trim(arrChk(1))
            Next

            dtHdr = FillData()

        End Sub

        'Private Sub btnRemove_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
        '    Dim i As Integer
        '    Dim strTemp, arrCheck(), arrTemp() As String
        '    Dim blnDeleted As Boolean

        '    ' --- Get Vessel Selection -------------------------------------------------
        '    strTemp = Trim(Request("chkname"))
        '    If Trim(strTemp) = "" Then Exit Sub
        '    arrTemp = Split(strTemp, ",")
        '    ' --------------------------------------------------------------------------

        '    ' --- Delete selected Vessel -----------------------------------------------
        '    For i = 0 To arrTemp.Length - 1
        '        arrCheck = Split(arrTemp(i), "|")
        '        If arrCheck.Length < 3 Then ReDim Preserve arrCheck(2)
        '        blnDeleted = POFxn.RemoveVessel(arrCheck(0), IIf(Val(arrCheck(2)) < 1, "True", "False"))
        '        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        '            & IIf(blnDeleted, 1, 0) & "`" & Trim(arrCheck(1))
        '    Next
        '    ' --------------------------------------------------------------------------

        '    ' --- Reload Data ----------------------------------------------------------
        '    dtHdr = FillData()
        '    ' --------------------------------------------------------------------------
        'End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.VesselNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VESSELNAV', VesselNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intOpenMode <> 1 And Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(780, screen.availHeight - 40, true);" & vbNewLine)
            End If
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction() {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkname_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkname_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Vessel.'); return; }" & vbNewLine)
            sbScript.Append("   if(!confirm('Are you sure to remove the selected Vessel(s)?')) return;" & vbNewLine)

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
