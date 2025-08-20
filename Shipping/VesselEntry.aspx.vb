Namespace BuyerEaseBH

    Partial Class VesselEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As DataSet
        Public dtHdr, dtItemDtl, dtAWBDtl, dtContDtl, dtFormConfig As DataTable

        Public strOptionID, strpRowID, strInvoiceRowID, strAuditLog, strCaptionConfigPrefix As String
        Public intOpenMode, intMode, intDtFormat, intSaveSuccess, intEntryMode, intVesselHasData, intSailedOut, IsTabView As Integer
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

#Region " Load Form "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(VesselEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intEntryMode = Val(Request("EntryMode"))
            strInvoiceRowID = Trim(Request("InvoiceRowID"))
            intOpenMode = Val(Request("OpenMode"))
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

            If Trim(Request("hdRowID")) <> "" Then strpRowID = Trim(Request("hdRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the " & IIf(intEntryMode = 1, "Final Consolidation for the ", "") & "Vessel?')")
            Me.Title = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~61~01")) _
                & IIf(intEntryMode = 1, "", " - " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~61~02")))

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("VESSELENTRY")
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("VESSELENTRY ")
            BuildClientSideScript()
        End Sub
#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region
#Region " Tab View Config "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Sub SaveTabConfig(ByVal strFormID As String, ByVal intNewSetting As Int16)
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveTabConfig(strFormID, intNewSetting)
        End Sub
#End Region
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim drow As DataRow

            ' ================= Load Header ==================================================================== 
            strQry = " Select ISNULL(VH.pRowID,'') as pRowID, ISNULL(VH.Status,0) as Status, " & _
                " ISNULL(VH.VesselDescr,'') as VesselDescr, ISNULL(VH.LRTeamID,'') as LRTeamID, " & _
                " ISNULL(VH.ShipViaID,'') as ShipViaID, ISNULL(GMShip.numVal1,0) as ShipMode, " & _
                " ISNULL(VH.PortLoadingID,'') as PortLoadingID, ISNULL(GMLoad.MainDescr,'') as PortofLoading, " & _
                " ISNULL(VH.PortDischargeID,'') as PortDischargeID, ISNULL(GMDisc.MainDescr,'') as PortofDischarge, " & _
                " VH.ETAOrigin, VH.ETD, VH.ETA, VH.ActETD, VH.ActETA, VH.InDCDate, " & _
                " ISNULL(VH.ServiceProviderID,'') as ServiceProviderID, " & _
                " ISNULL(gds.Maindescr,'') as ServiceProvider," & _
                " ISNULL(VH.Remarks,'') as Remarks, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",VH.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",VH.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(umAdd.UserName,'') As recAddUserName, " & _
                " daysETAOrigin = ISNULL(DateDiff(day, VH.ETAOrigin, VH.ETD),0), " & _
                " daysET = ISNULL(DateDiff(day, VH.ETD, VH.ETA),0), " & _
                " daysETA = ISNULL(DateDiff(day, VH.ETA, VH.InDCDate),0)," & _
                " daysDC = ISNULL(DateDiff(day, VH.InDCDate, VH.ACTETA),0), "

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~83~01")) < 1 Then    ' Commission Note once Vessel is sailed-out
                strQry &= " (Case When ActETD is null Then 0 " & _
                    "           Else (Select Count(*) From VesselAWBDtl va0 " & _
                    "                   Inner join InvoiceHdr iHdr On iHdr.AWBNo = va0.pRowID " & _
                    "                   Where va0.VesselHdrID = VH.pRowID And iHdr.CommissionDt is not null) " & _
                    "           End) As IsCommissioned, "
            Else
                strQry &= " 0 As IsCommissioned, "
            End If

            strQry &= " (Select Count(*) from Enclosures e1 Where e1.ContextType = '67' And e1.ContextID = VH.pRowID) As EnclCount " & _
                " From VesselHeader VH " & _
                " Left join GenMst GMShip On GMShip.GenID = '175' And GMShip.pGenRowID = VH.ShipViaID " & _
                " Left join GenMst GMLoad On GMLoad.GenID = '177' And GMLoad.pGenRowID = VH.PortLoadingID " & _
                " Left join GenMst GMDisc On GMDisc.GenID = '177' And GMDisc.pGenRowID = VH.PortDischargeID " & _
                " Left outer join UserMaster um On um.pUserID = VH.recUser " & _
                " Left outer join UserMaster umAdd On umAdd.pUserID = VH.recAddUser " & _
                " Left Join gdserviceprovider gds on gds.pGenRowID = VH.ServiceProviderID " & _
                " Where VH.pRowID = '" & strpRowID & "' "
            'If CommonFxn.User.ContactType > 0 Then
            '    ' Final Consolidation
            '    strValue = " Select va0.VesselHdrID from VesselAWBDtl va0 " & _
            '        " Inner join InvoiceHdr iHdr On iHdr.AWBNo = va0.pRowID " & _
            '        " Where va0.VesselHdrID = VH.pRowID " & _
            '        "  And " & IIf(CommonFxn.User.ContactType = 2, "va0.VendorID", "va0.CustomerID") & _
            '        "               = '" & CommonFxn.User.ContactID & "' "

            '    ' Initial Consolidation
            '    strValue &= "       UNION                " & _
            '        "   Select vi0.VesselHdrID from VesselPOItemDtl vi0 " & _
            '        "       Inner Join POItemHdr POItem on POItem.pRowID = vi0.POItemHdrRowID " & _
            '        "       Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
            '        "       Where vi0.VesselHdrID = VH.pRowID " & _
            '        "           And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.VendorID", "POHdr.CustomerID") & _
            '        "                       = '" & CommonFxn.User.ContactID & "' "
            '    strQry &= " And VH.pRowID in (" & strValue & ") "
            'End If

            Dataset = CommonFxn.GetData(strQry)
            dtHdr = Dataset.Tables(0)

            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drow = dtHdr.NewRow()
                drow.Item("pRowID") = strpRowID
                drow.Item("Status") = 0
                drow.Item("VesselDescr") = ""
                drow.Item("LRTeamID") = ""
                drow.Item("ShipViaID") = ""
                drow.Item("ShipMode") = 0
                drow.Item("PortLoadingID") = ""
                drow.Item("PortofLoading") = ""
                drow.Item("PortDischargeID") = ""
                drow.Item("PortofDischarge") = ""
                drow.Item("ETAOrigin") = Now()
                drow.Item("ETD") = Now()
                drow.Item("ETA") = DBNull.Value
                drow.Item("ActETD") = DBNull.Value
                drow.Item("ActETA") = DBNull.Value
                'drow.Item("InDCDate") = DBNull.Value
                drow.Item("ServiceproviderID") = ""
                drow.Item("ServiceProvider") = ""
                drow.Item("Remarks") = ""
                drow.Item("recUserName") = ""
                drow.Item("recAddUserName") = ""
                drow.Item("Remarks") = ""
                drow.Item("daysETAOrigin") = 0
                drow.Item("daysET") = 0
                drow.Item("daysETA") = 0
                drow.Item("daysDC") = 0
                drow.Item("IsCommissioned") = 0
                drow.Item("EnclCount") = 0
                dtHdr.Rows.Add(drow)

                If Trim(strInvoiceRowID) <> "" Then
                    strQry = " Select ISNULL(Inv.LRID, '') as LRID, Inv.ETD, " & _
                        " ISNULL(Inv.ShipVia, '') As ShipVia, " & _
                        " ISNULL(Inv.PortofLoading,'') As PortofLoading, ISNULL(GenL.MainDescr,'') As PortofLoadingDescr, " & _
                        " ISNULL(Inv.PortofDischarge,'') As PortofDischarge, ISNULL(GenD.MainDescr,'') As PortofDischargeDescr " & _
                        " From InvoiceHdr Inv " & _
                        " Left Join GenMst GenL On GenL.pGenRowID = Inv.PortofLoading " & _
                        " Left Join GenMst GenD On GenD.pGenRowID = Inv.PortofDischarge " & _
                        " Where Inv.pRowID = '" & Trim(strInvoiceRowID) & "' "
                    Dataset = CommonFxn.GetData(strQry)
                    If Dataset.Tables(0).Rows.Count > 0 Then
                        dtHdr.Rows(0).Item("LRTeamID") = Dataset.Tables(0).Rows(0).Item("LRID")
                        dtHdr.Rows(0).Item("ShipViaID") = Dataset.Tables(0).Rows(0).Item("ShipVia")
                        dtHdr.Rows(0).Item("PortLoadingID") = Dataset.Tables(0).Rows(0).Item("PortofLoading")
                        dtHdr.Rows(0).Item("PortofLoading") = Dataset.Tables(0).Rows(0).Item("PortofLoadingDescr")
                        dtHdr.Rows(0).Item("PortDischargeID") = Dataset.Tables(0).Rows(0).Item("PortofDischarge")
                        dtHdr.Rows(0).Item("PortofDischarge") = Dataset.Tables(0).Rows(0).Item("PortofDischargeDescr")
                        dtHdr.Rows(0).Item("ETD") = Dataset.Tables(0).Rows(0).Item("ETD")
                    End If
                End If
            Else
                intMode = 0
                ''-- Audit Trail -----------------------------------------------------
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recAddUserName"))
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                    strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                End If
            End If

            ' --- Set Mode ------------------------------------------------------------
            intSailedOut = IIf(IsDBNull(dtHdr.Rows(0).Item("ActETD")), 0, 1)
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            End If
            ' -------------------------------------------------------------------------
            ' ================================================================================================== 

            ' ================= Load Details =================================================================== 
            ' --- Load Initial Consolidation Details ----------------------------------
            strQry = " Select vItem.pRowID, vItem.POItemHdrRowID, vItem.ShippedQty, vItem.CBMPerUnit, vItem.WtPerUnit, " & _
                " ISNULL(POHdr.pRowID,'') as PORowID, ISNULL(gdPOLevel.MainDescr,'') As POLevelDescr, " & _
                " ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr, " & _
                " POHdr.Status As POStatus, POItem.Status As ItemStatus, POHdr.OrderType, " & _
                " POItemStatus = dbo.fnPOItemStatus(POHdr.Status, POItem.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " ISNULL(POHdr.IIPoNo,'') AS IIPoNo, Convert(int, POHdr.POType) As POTypeID, POHdr.BuyerPODt,  POHdr.ReciptDate, " & _
                " " & _
                " ISNULL(POHdr.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') As TeamDescr, ISNULL(teamCo.UserName,'') As teamCoOrdinator, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(shMR.UserName,'') As MR, " & _
                " ISNULL(POHdr.QRID,'') As MRTeam, ISNULL(shQR.UserName,'') As QR, " & _
                " ISNULL(shLR.UserName,'') As LR, ISNULL(shQPA.UserName,'') As QPA, " & _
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
                " POItem.Qty As OrderQty,IsNull(POItem.ShippedQty,0) As POItemShippedQty , ISNULL(POItem.ItemID,'') As ItemID, ISNULL(Itm.ItemNo,'') As ItemNo, POItem.CustomerItemRef, POItem.ItemSet, " & _
                " " & _
                " POItem.DeliveryDt, POItem.ConfirmDelDt, ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt) As ShipTargetDt, " & _
                " POItem.ExFactory, POItem.ExtendedDt, POItem.InDCDate, POItem.InStoreDate, " & _
                " ISNULL((Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "                   Where DlyExtn.POItemHdrID = POItem.pRowID),0) As NoOfExtension, " & _
                " ISNULL(POItem.ExtendedDt,ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt)) As LatestDelDt, " & _
                " ISNULL(POItem.ETD,ISNULL(POItem.ExtendedDt,ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt))) As ETD, " & _
                " " & _
                " CurrDescr = (Case When ISNULL(GenC.Abbrv,'') = '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                " ISNULL(GenPay.MainDescr,'') As PayTermDescr, ISNULL(GenP.MainDescr,'') As PriceTermDescr, ISNULL(GenSea.MainDescr,'') As SeasonDescr, " & _
                " ISNULL(POItem.ShipModeID,'') As ShipModeID, ISNULL(gdShip.MainDescr,'') as ShipModeDescr, ISNULL(GenS.MainDescr,'') as ShipmentTerm, " & _
                " ISNULL(POItem.PortofLoadingID,'') As PortofLoadingID, ISNULL(gdLoad.MainDescr,'') as PortofLoadingDescr, " & _
                " ISNULL(POItem.PortofDischargeID,'') As PortofDischargeID, ISNULL(gdDisc.MainDescr,'') as PortofDischargeDescr, " & _
                " ISNULL(POItem.Destination,'') As FinalDestinaton, " & _
                " ISNULL((Select SUM(n1.ShippedQty) From VesselPOItemDtl n1 " & _
                "           Where n1.POItemHdrRowID = POItem.pRowID  And n1.VesselHdrID <> vItem.VesselHdrID ),0) as PlannedTD, " & _
                " ISNULL(POItem.ColorID,'') as ColorID, ISNULL(GenColor.MainDescr,'') as Color, 0 As removeFlag, ISNULL(POItem.OPCBM,0) As OPCBMPerUnit " & _
                " From VesselPOItemDtl vItem " & _
                " Inner Join POItemHdr POItem on POItem.pRowID = vItem.POItemHdrRowID " & _
                " Inner Join POHdr POHdr on POHdr.pRowID  = POItem.POID " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join UserMaster teamCo On teamCo.pUserID = Team.COUserID " & _
                " Left Join SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader shQR on shMR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader shLR on shLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader shQPA on shQPA.pRowID = POHdr.QPAID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = POHdr.ShipTo " & _
                " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = POHdr.BillTo " & _
                " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
                " Left Join ItemMst Itm On Itm.pRowID = POItem.ItemID " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                " Left join GenMst gdShip On gdShip.pGenRowID = POItem.ShipModeID " & _
                " Left join GenMst gdLoad On gdLoad.pGenRowID = POItem.PortofLoadingID " & _
                " Left join GenMst gdDisc On gdDisc.pGenRowID = POItem.PortofDischargeID " & _
                " Left join GenMst GenColor On GenColor.pGenRowID = POItem.ColorID and GenColor.GenID = '010'" & _
                " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = POHdr.POLevelID " & _
                " Left Join GenMst GenPrjName On GenPrjName.pGenRowID = POHdr.ProjectName " & _
                " Left Join GenMst GenPOCatg On GenPOCatg.pGenRowID = POHdr.POCatgID " & _
                " Where vItem.VesselHdrID = '" & strpRowID & "' "
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " And POHdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
                'If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And POHdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
                ' If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And POHdr.MerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            End If
            strQry &= " Order by POHdr.pRowID, vItem.pRowID "
            ' --- Load BL / AWB Details -----------------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select ISNULL(AWB.pRowID,'') as pRowID, " & _
                " ISNULL(AWB.AWBNo,'') as AWBNo, ISNULL(AWB.HAWBNo,'') as HAWBNo, AWB.AWBDate, " & _
                " ISNULL(AWB.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayNAme,'') as CustomerDescr, ISNULL(Cust.ContainerInfo,1) as ContainerInfo, " & _
                " ISNULL(AWB.VendorID,'') as VendorID, ISNULL(Ven.DisplayName,'') as VendorDescr, ISNULL(Ven.AssociateTypeID,'') as VendorTypeID, " & _
                " ISNULL(AWB.AWBCarton,0) as AWBCarton, ISNULL(AWB.AWBVolume,0) as AWBCBM, " & _
                " ISNULL(AWB.AWBGrossWt,0) as AWBGrossWt, 0 as RemoveFlag " & _
                " From  VesselAWBDtl AWB " & _
                " Left join AssoHeader Cust On Cust.pRowID = AWB.CustomerID " & _
                " Left join AssoHeader Ven On Ven.pRowID = AWB.VendorID " & _
                " Where VesselHdrID = '" & strpRowID & "' "
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " And AWB.CustomerID = '" & CommonFxn.User.ContactID & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " And AWB.VendorID = '" & CommonFxn.User.ContactID & "' "
            End If

            ' --- Load Container Details ----------------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select ISNULL(VCD.pRowID,'') as pRowID, " & _
                " ISNULL(VCD.VesselHdrID,'') as VesselHdrID, " & _
                " ISNULL(VCD.ContainerNo,'') as ContainerNo, " & _
                " ISNULL(VCD.ContainerTypeID,'') as ContainerTypeID, ISNULL(GM.MainDescr,'') as ConTypeDescr, " & _
                " ISNULL(GM.Abbrv,0) as CBM, ISNULL(GM.numVal1,0) as Weight, " & _
                " ISNULL((Select SUM(NoofCarton) from VesselContainerCartonsDtl " & _
                "       Where VesselContainerRowID = VCD.pRowID),0) as LoadedCartons, "
            If CommonFxn.User.ContactType > 0 Then
                strQry &= " ISNULL((Select SUM(ccd.NoofCarton) from VesselContainerCartonsDtl ccd " & _
                    "       Inner Join InvoicePack InvPack on InvPack.pRowID = ccd.InvoicePackRowID " & _
                    "       Inner Join InvoiceHdr Inv on Inv.pRowID = InvPack.InvHdrID " & _
                    "           And " & IIf(CommonFxn.User.ContactType = 1, "Inv.CustomerID", "Inv.VendorID") & " <> '" & CommonFxn.User.ContactID & "' " & _
                    "       Where ccd.VesselContainerRowID = VCD.pRowID),0) as LoadedOthersCartons, "
            Else : strQry &= " 0 as LoadedOthersCartons, "
            End If
            strQry &= " 0 as RemoveFlag " & _
                " From VesselContainerDtl VCD " & _
                " Left Join GenMSt GM On GM.GenID = '325' And GM.pGenRowID = VCD.ContainerTypeID " & _
                " Where VCD.VesselHdrID = '" & strpRowID & "' "
            If CommonFxn.User.ContactType > 0 And (intSailedOut > 0 Or intMode < 1) Then
                strQry &= " And VCD.pRowID in " & _
                    "   (Select ccd.VesselContainerRowID From VesselContainerCartonsDtl ccd " & _
                    "       Inner Join InvoicePack InvPack on InvPack.pRowID = ccd.InvoicePackRowID " & _
                    "       Inner Join InvoiceHdr Inv on Inv.pRowID = InvPack.InvHdrID " & _
                    "       Where ccd.VesselContainerRowID = VCD.pRowID "
                If CommonFxn.User.ContactType = 1 Then
                    strQry &= " And (Case When Convert(int,Inv.POType) > 50 Then Inv.CompanyID Else Inv.CustomerID End) = '" & CommonFxn.User.ContactID & "' "
                ElseIf CommonFxn.User.ContactType = 2 Then
                    strQry &= " And (Case When Convert(int,Inv.POType) < 20 Or Convert(int,Inv.POType) > 50 Then Inv.VendorID Else Inv.CompanyID End) = '" & CommonFxn.User.ContactID & "' "
                End If
                strQry &= "   )"
            End If

            Dataset = CommonFxn.GetData(strQry)
            dtItemDtl = Dataset.Tables(0)
            dtAWBDtl = Dataset.Tables(1)
            dtContDtl = Dataset.Tables(2)
            ' ================================================================================================== 

            ' ================= Set Mode & Combos ============================================================== 

            ' --- Set & Load Combos ---------------------------------------------------
            If Not Page.IsPostBack Then
                FrontObject.FillGenDef(cboShipVia, "175")
                FrontObject.FillSubTeam(cboLR, "'02'", "", "", IIf(Trim(strpRowID) = "", CommonFxn.User.ID, ""))

                FrontObject.FindDropDown(cboLR, Trim(dtHdr.Rows(0).Item("LRTeamID")))
                FrontObject.FindDropDown(cboShipVia, dtHdr.Rows(0).Item("ShipViaID"))
            End If
            ' -------------------------------------------------------------------------
            intVesselHasData = dtAWBDtl.Rows.Count '+ dtItemDtl.Rows.Count

            cboLR.Visible = intMode > 0 And Trim(strpRowID) = "" And cboLR.Items.Count > 1
            cboShipVia.Visible = intMode > 0 And intVesselHasData = 0 And cboShipVia.Items.Count > 1

            btnUpdate.Visible = intMode > 0 And cboShipVia.Items.Count > 0 _
                And (cboLR.Items.Count > 0 Or CommonFxn.User.ContactType > 0)
            btnDelete.Visible = Trim(strpRowID) <> "" And intSailedOut = 0 And CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "021") _
                And (intEntryMode = 1 Or (intEntryMode = 0 And dtAWBDtl.Rows.Count < 1))
            ' ================================================================================================== 
            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub FillInitialGrid()
            If Trim(dtHdr.Rows(0).Item("pRowID")) = "" Or intEntryMode > 0 Then Exit Sub

            Dim j, intSrNo, intRow As Integer
            Dim strPOID, strValue, strValue2, strPORef, strItemRef, strTooltip, strItemBody As String
            Dim dRow() As DataRow
            Dim dblOrderQty, dblPlannedTD, dblShippedQty, dblCBMPerUnit, dblWtPerUnit, dblOPCBMPerUnit, dblBaltoShip As Double
            Dim blnPORepeat As Boolean
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "IinitialConsolidation")
            strCaptionConfigPrefix = "76~" & IIf(dtItemDtl.Select("POTypeID > 50").Length > 0, "31", "21") & "~"
            ' == Put Table Title ======================================================================================
            Response.Write("<table name='exHdrIinitialConsolidation' id='exHdrIinitialConsolidation' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='20'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "IinitialConsolidation" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgIinitialConsolidation' id='exImgIinitialConsolidation' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='97%' colspan='3' align='left' valign='middle' class='BorderTopSilver questext2 Bold SmallCap'>")
            Response.Write("&nbsp;<a id='IinitialConsolidation' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "IinitialConsolidation" & Chr(34) & ")'>")
            Response.Write("PO Item Details")
            If dtItemDtl.Rows.Count > 0 Then Response.Write(" [" & Format(dtItemDtl.Rows.Count, "##,##0") & "]")
            Response.Write("&nbsp;</td>")
            Response.Write("<td id='exIinitialConsolidation' name='exIinitialConsolidation' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightWhite questext2'>")
            If intMode > 0 Then
                If cboShipVia.Items.Count > 0 And (cboLR.Items.Count > 0 Or CommonFxn.User.ContactType > 0) Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")'/>")
                Response.Write("<input id='btnAddPOItem' class='InputTopButton AncHomePage XXSmall' type='button' value='Add' onclick='javascript:OpenDtlHelp(" & Chr(34) & "INITIAL" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' name='btnAddPOItem'/>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            Response.Write("<tr id='exIinitialConsolidation' name='exIinitialConsolidation' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' == Put Column Heading ===================================================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite BorderLeftSilver'>Sr.<br />No.</td>")
            Response.Write("<td colspan='2' nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>PO No.</td>")
            Response.Write("<td colspan='2' nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Item<br />Reference</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Order<br />Quantity</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Planned<br>Till Date</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Balance<br>To Ship Qty</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Load in<br>this Vessel</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>CBM<br>per piece</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Master CBM<br>per piece</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Total</br> Master CBM</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Weight<br>per piece</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Customer</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Vendor</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Team</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & "</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & "</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Voyage</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightSilver BorderTopWhite'>Remove</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            ' == Put Details ==========================================================================================
            strPOID = "" : intSrNo = 0 : dblOrderQty = 0 : dblPlannedTD = 0 : dblShippedQty = 0 : dblCBMPerUnit = 0 : dblWtPerUnit = 0 : dblOPCBMPerUnit = 0 : dblBaltoShip = 0
            For j = 0 To dtItemDtl.Rows.Count - 1
                ' -- Set Variables --------------------------------
                blnPORepeat = dtItemDtl.Rows(j).Item("PORowID") = Trim(strPOID)
                dRow = dtItemDtl.Select("PORowID = '" & dtItemDtl.Rows(j).Item("PORowID") & "'")
                intRow = dRow.Length
                dblOrderQty += dtItemDtl.Rows(j).Item("OrderQty")
                dblPlannedTD += dtItemDtl.Rows(j).Item("PlannedTD")
                dblShippedQty += dtItemDtl.Rows(j).Item("ShippedQty")
                dblCBMPerUnit += (dtItemDtl.Rows(j).Item("ShippedQty") * dtItemDtl.Rows(j).Item("CBMPerUnit"))
                dblOPCBMPerUnit += (dtItemDtl.Rows(j).Item("ShippedQty") * dtItemDtl.Rows(j).Item("OPCBMPerUnit"))
                dblWtPerUnit += (dtItemDtl.Rows(j).Item("ShippedQty") * dtItemDtl.Rows(j).Item("WtPerUnit"))
                dblBaltoShip += (Format(dtItemDtl.Rows(j).Item("OrderQty"), "##0") - Format(dtItemDtl.Rows(j).Item("POItemShippedQty"), "##0"))
                ' -------------------------------------------------

                ' ------ Build PO Ref -----------------------------
                strPORef = IIf(Trim(dtItemDtl.Rows(j).Item("BuyerPONo")) = "", Trim(dtItemDtl.Rows(j).Item("IIPONo")), Trim(dtItemDtl.Rows(j).Item("BuyerPONo")))
                strCaptionConfigPrefix = "76~" & IIf(Val(dtItemDtl.Rows(j).Item("POTypeID")) > 50, "31", "21") & "~"
                ' -------------------------------------------------

                ' ------ Build Item Ref ---------------------------
                strItemRef = ""
                If Trim(dtItemDtl.Rows(j).Item("CustomerItemRef")) <> "" Then
                    strItemRef &= Trim(dtItemDtl.Rows(j).Item("CustomerItemRef"))
                ElseIf Trim(dtItemDtl.Rows(j).Item("ItemID")) = "" Then
                    strItemRef &= Trim(dtItemDtl.Rows(j).Item("ItemSet"))
                Else
                    strItemRef &= FrontObject.removeZeros(dtItemDtl.Rows(j).Item("ItemNo"), 2)
                End If
                If Trim(dtItemDtl.Rows(j).Item("Color")) <> "" Then strItemRef &= " (" & Trim(dtItemDtl.Rows(j).Item("Color")) & ")"
                ' -------------------------------------------------

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(dtItemDtl.Rows(j).Item("BuyerPONo")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("BuyerPONo")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtItemDtl.Rows(j).Item("POTypeID")) > 50, "72~31~31", "72~21~21"))) & ":</b> " & Trim(dtItemDtl.Rows(j).Item("IIPONO")) & "<br />"
                strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtItemDtl.Rows(j).Item("PORowID")), 3) & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtItemDtl.Rows(j).Item("ItemNo")), 2)), "'", "&#039;")
                If Trim(dtItemDtl.Rows(j).Item("Color")) <> "" Then strItemBody &= " (" & Replace(Trim(dtItemDtl.Rows(j).Item("Color")), "'", "&#039;") & ")"
                strItemBody &= "<br />"

                If dtItemDtl.Rows(j).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtItemDtl.Rows(j).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Trim(dtItemDtl.Rows(j).Item("ProjectNameDescr")) & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Trim(dtItemDtl.Rows(j).Item("POLevelDescr")) & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>Category:</b> " & Trim(dtItemDtl.Rows(j).Item("POCategoryDescr")) & "<br />"
                If dtItemDtl.Rows(j).Item("POStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                        & "<b>PO is " & FrontObject.PurchaseOrderStatus(Val(dtItemDtl.Rows(j).Item("POStatus")), FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & "</b></span><br />"
                End If
                If dtItemDtl.Rows(j).Item("ItemStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                        & "<b>Item is " & FrontObject.PurchaseOrderStatus(Val(dtItemDtl.Rows(j).Item("ItemStatus")), FrontCommon.StatusType.Caption) & "</b></span><br />"
                End If
                strItemBody &= "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtItemDtl.Rows(j).Item("POItemStatus")), FrontCommon.StatusType.Caption) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------
                Response.Write("<tr>")

                ' Sr No.
                If Not blnPORepeat Then
                    Response.Write("<td width='1%' rowspan='" & intRow & "' nowrap align='right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 BorderRight XXSmall'>")
                    intSrNo += 1
                    Response.Write("&nbsp;" & intSrNo & "." & "&nbsp;")
                    Response.Write("&nbsp;</td>")
                End If
                'Response.Write("<td width='1%' nowrap align='right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 BorderRight XXSmall'>")
                'intSrNo += 1
                'Response.Write("&nbsp;" & intSrNo & "." & "&nbsp;")
                'Response.Write("&nbsp;</td>")

                ' PO Status
                If Not blnPORepeat Then
                    Response.Write("<td " & strTooltip & " rowspan='" & intRow & "' nowrap align='left' valign='top' class='BorderTop questext2 XXSmall'>")
                    strValue = FrontObject.PurchaseOrderStatus(Val(dtItemDtl.Rows(j).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                    strValue2 = FrontObject.PurchaseOrderStatus(Val(dtItemDtl.Rows(j).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                    Response.Write("<img alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue & "' />")
                    Response.Write("</td>")
                End If

                ' PO No.
                If Not blnPORepeat Then
                    Response.Write("<td " & strTooltip & " rowspan='" & intRow & "' nowrap align='left' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                    Response.Write("<a class='questext' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtItemDtl.Rows(j).Item("PORowID")) & Chr(34) & ")'>")
                    Response.Write(strPORef & "</a>&nbsp;</td>")
                End If

                'Item Status
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderTop questext2 XXSmall'>")
                strValue = FrontObject.PurchaseOrderStatus(Val(dtItemDtl.Rows(j).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                strValue2 = FrontObject.PurchaseOrderStatus(Val(dtItemDtl.Rows(j).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                Response.Write("<img alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue & "' />")
                Response.Write("</td>")


                'Item Reference
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<a class='questext'  href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(dtItemDtl.Rows(j).Item("POItemHdrRowID")) & Chr(34) & "," & Chr(34) & Trim(dtItemDtl.Rows(j).Item("PORowID")) & Chr(34) & ")'>")
                Response.Write(strItemRef & "</a>&nbsp;</td>")

                'Ordered Qty
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtOrderQty' name='txtOrderQty' value='" & Format(dtItemDtl.Rows(j).Item("OrderQty"), "##0") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' Planned Qty
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtPlannedTD' name='txtPlannedTD' value='" & Format(dtItemDtl.Rows(j).Item("PlannedTD"), "##0") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' Balance to Ship Qty .... Added By Vivek Singh 02-Apr-2016 
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>" & Format(dtItemDtl.Rows(j).Item("OrderQty"), "##0") - Format(dtItemDtl.Rows(j).Item("POItemShippedQty"), "##0") & "</td>")


                ' Plan Now Qty
                strValue = IIf(dtItemDtl.Rows(j).Item("ShippedQty") > dtItemDtl.Rows(j).Item("OrderQty") - dtItemDtl.Rows(j).Item("PlannedTD"), "color:#ef5518;", "")
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtShippedQty' name='txtShippedQty' maxLength='8' value='" & Format(dtItemDtl.Rows(j).Item("ShippedQty"), "##0") & "' " & IIf(intMode > 0 And intSailedOut = 0, " onblur='CheckShippedQty()' ", " readonly ") & "  class='InputNoBorder questext2 XXSmall' style='width:100%;" & strValue & "text-align:right' />")
                Response.Write("<input id='hdpRowID' name='hdpRowID' type='hidden' value='" & Trim(dtItemDtl.Rows(j).Item("pRowID")) & "'>")
                Response.Write("<input id='hdPOItemHdrRowID' name='hdPOItemHdrRowID' type='hidden' value='" & Trim(dtItemDtl.Rows(j).Item("POItemHdrRowID")) & "'>")
                Response.Write("</td>")

                ' CBM per piece
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtCBMPerUnit' name='txtCBMPerUnit' maxLength='8' value='" & Format(dtItemDtl.Rows(j).Item("CBMPerUnit"), "##0.###") & "' " & IIf(intMode > 0 And intSailedOut = 0, " onblur='CheckShippedQty()' ", " readonly ") & "  class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' Master CBM per piece
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtOPCBMPerUnit' name='txtOPCBMPerUnit' maxLength='8' value='" & Format(dtItemDtl.Rows(j).Item("OPCBMPerUnit"), "##0.###") & "' readonly  class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' Total Master CBM
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtTtlOPCBMPerUnit' name='txtTtlOPCBMPerUnit' maxLength='8' value='" & Format((dtItemDtl.Rows(j).Item("ShippedQty") * dtItemDtl.Rows(j).Item("OPCBMPerUnit")), "##0.###") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' Weight per piece
                Response.Write("<td nowrap align='right' valign='top' class='BorderTop questext2 BorderRight XXSmall'>")
                Response.Write("<input type='text' id='txtWtPerUnit' name='txtWtPerUnit' maxLength='8' value='" & Format(dtItemDtl.Rows(j).Item("WtPerUnit"), "##0.###") & "' " & IIf(intMode > 0 And intSailedOut = 0, " onblur='CheckShippedQty()' ", " readonly ") & "  class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(dtItemDtl.Rows(j).Item("MR")) <> "" Then strItemBody &= "<b>M R:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("MR")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("Buyer")) <> "" Then strItemBody &= "<b>Buyer:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("Buyer")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("VendorContact")) <> "" Then strItemBody &= "<b>Vendor Contact:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("VendorContact")), "'", "&#039;") & "<br />"
                strItemBody &= "<br />"

                If Trim(dtItemDtl.Rows(j).Item("TeamDescr")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & ":</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("TeamDescr")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("TeamCoOrdinator")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & ":</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("TeamCoOrdinator")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("LR")) <> "" Then strItemBody &= "<b>L R:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("LR")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("QR")) <> "" Then strItemBody &= "<b>Q R:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("QR")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("QPA")) <> "" Then strItemBody &= "<b>Q P A:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("QPA")), "'", "&#039;") & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                If Trim(dtItemDtl.Rows(j).Item("ShipToDescr")) <> "" Then strItemBody &= "<b>Ship To:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("ShipToDescr")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("BillToDescr")) <> "" Then strItemBody &= "<b>Bill To:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("BillToDescr")), "'", "&#039;") & "<br />"

                If Trim(dtItemDtl.Rows(j).Item("SeasonDescr")) <> "" Then strItemBody &= "<b>Season:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("SeasonDescr")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("PayTermDescr")) <> "" Then strItemBody &= "<b>Payment Terms:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("PayTermDescr")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("PriceTermDescr")) <> "" Then strItemBody &= "<b>Price Terms:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("PriceTermDescr")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("CurrDescr")) <> "" Then strItemBody &= "<b>Currency:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("CurrDescr")), "'", "&#039;") & "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtItemDtl.Rows(j).Item("POItemStatus")), FrontCommon.StatusType.Caption) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                'Customer
                If Not blnPORepeat Then
                    strValue = Trim(dtItemDtl.Rows(j).Item("Customer"))
                    If Trim(dtItemDtl.Rows(j).Item("Buyer")) & Trim(dtItemDtl.Rows(j).Item("Department")) <> "" Then
                        strValue &= "<br /><span class='questext2 XXSmall'>("
                        If Trim(dtItemDtl.Rows(j).Item("Buyer")) <> "" Then strValue &= Trim(dtItemDtl.Rows(j).Item("Buyer"))
                        If Trim(dtItemDtl.Rows(j).Item("Buyer")) <> "" And Trim(dtItemDtl.Rows(j).Item("Department")) <> "" Then strValue &= ", "
                        If Trim(dtItemDtl.Rows(j).Item("Department")) <> "" Then strValue &= Trim(dtItemDtl.Rows(j).Item("Department"))
                        strValue &= ")</span>"
                    End If
                    Response.Write("<td " & strTooltip & " rowspan='" & intRow & "' nowrap align='left' valign='top' class='BorderRight BorderTop BorderRight questext2'>")
                    Response.Write(strValue)
                    Response.Write("&nbsp;</td>")
                End If

                'Vendor
                If Not blnPORepeat Then
                    strValue = Trim(dtItemDtl.Rows(j).Item("Vendor"))
                    If Trim(dtItemDtl.Rows(j).Item("VendorContact")) <> "" Then
                        strValue &= "<br /><span class='questext2 XXSmall'>(" & Trim(dtItemDtl.Rows(j).Item("VendorContact")) & ")</span>"
                    End If
                    Response.Write("<td " & strTooltip & " rowspan='" & intRow & "' nowrap align='left' valign='top' class='BorderRight BorderTop BorderRight questext2'>")
                    Response.Write(strValue)
                    Response.Write("&nbsp;</td>")
                End If

                ' Team
                If Not blnPORepeat Then
                    strValue = Trim(dtItemDtl.Rows(j).Item("TeamDescr"))
                    If Trim(dtItemDtl.Rows(j).Item("MR")) <> "" Then strValue &= "<br /><span class='questext2 XXSmall'>M R: " & Trim(dtItemDtl.Rows(j).Item("MR")) & "</span>"
                    If Trim(dtItemDtl.Rows(j).Item("QR")) <> "" Then strValue &= "<br /><span class='questext2 XXSmall'>Q R: " & Trim(dtItemDtl.Rows(j).Item("QR")) & "</span>"
                    Response.Write("<td " & strTooltip & " rowspan='" & intRow & "' nowrap align='left' valign='top' class='BorderRight BorderTop BorderRight questext2'>")
                    Response.Write(strValue)
                    Response.Write("&nbsp;</td>")
                End If

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Not IsDBNull(dtItemDtl.Rows(j).Item("ExtendedDt")) Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>" & FrontObject.ConvertInt2String(dtItemDtl.Rows(j).Item("NoOfExtension")) & " Extention:</b> " _
                    & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ExtendedDt"), intDtFormat, True, False) _
                    & "</span><br />"
                End If
                If Not IsDBNull(dtItemDtl.Rows(j).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ETD"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtItemDtl.Rows(j).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ShipTargetDt"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtItemDtl.Rows(j).Item("ConfirmDelDt")) Then
                    strItemBody &= "<span " & IIf(IsDBNull(dtItemDtl.Rows(j).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
                End If
                If Not IsDBNull(dtItemDtl.Rows(j).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ExFactory"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtItemDtl.Rows(j).Item("DeliveryDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("DeliveryDt"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtItemDtl.Rows(j).Item("InDCDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("InDCDate"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtItemDtl.Rows(j).Item("InStoreDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("InStoreDate"), intDtFormat, True, False) & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                If Trim(dtItemDtl.Rows(j).Item("ShipModeDescr")) <> "" Then strItemBody &= "<b>Ship Via:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("ShipModeDescr")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("ShipmentTerm")) <> "" Then strItemBody &= "<b>Ship Term:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("ShipmentTerm")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("PortofLoadingDescr")) <> "" Then strItemBody &= "<b>Port of Loading:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("PortofLoadingDescr")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("PortofDischargeDescr")) <> "" Then strItemBody &= "<b>Port of Discharge:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("PortofDischargeDescr")), "'", "&#039;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("FinalDestinaton")) <> "" Then strItemBody &= "<b>Final Desitinition:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("FinalDestinaton")), "'", "&#039;") & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtItemDtl.Rows(j).Item("POItemStatus")), FrontCommon.StatusType.Caption) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                ' Confirm Del Date
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderRight BorderTop BorderRight questext2 XXSmall'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ConfirmDelDt"), intDtFormat, True))
                Response.Write("</span>&nbsp;</td>")

                ' Latest Del Date
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderRight BorderTop BorderRight questext2 XXSmall'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("LatestDelDt"), intDtFormat, True))
                Response.Write("</span>&nbsp;</td>")

                ' Ex-Factory Date
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderRight BorderTop BorderRight questext2 XXSmall'>")
                If CommonFxn.DateCheck.GetDatesDifference(dtItemDtl.Rows(j).Item("ExFactory"), dtHdr.Rows(0).Item("ETD")) < 0 Then Response.Write("<span class='ErrorMessage XXSmall'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ExFactory"), intDtFormat, True))
                Response.Write("</span>&nbsp;</td>")

                'In-Dc Date 
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderRight BorderTop BorderRight questext2 XXSmall'>")
                If CommonFxn.DateCheck.GetDatesDifference(dtItemDtl.Rows(j).Item("InDCDate"), dtHdr.Rows(0).Item("InDCDate")) < 0 Then Response.Write("<span class='ErrorMessage XXSmall'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("InDCDate"), intDtFormat, True))
                Response.Write("</span>&nbsp;</td>")

                'In-Store Date
                Response.Write("<td " & strTooltip & " nowrap align='left' valign='top' class='BorderRight BorderTop BorderRight questext2 XXSmall'>")
                If CommonFxn.DateCheck.GetDatesDifference(dtItemDtl.Rows(j).Item("InstoreDate"), dtHdr.Rows(0).Item("ActETA")) < 0 Then Response.Write("<span class='ErrorMessage XXSmall'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("InstoreDate"), intDtFormat, True))
                Response.Write("</span>&nbsp;</td>")

                ' Voyage
                strValue = ""
                If Trim(dtItemDtl.Rows(j).Item("PortofLoadingDescr")) <> "" Then
                    strValue &= "<span class='" & IIf(Trim(dtItemDtl.Rows(j).Item("PortofLoadingID")) <> Trim(dtHdr.Rows(0).Item("PortLoadingID")), "ErrorMessage", "questext2") & " XXSmall'>From " & Trim(dtItemDtl.Rows(j).Item("PortofLoadingDescr")) & "&nbsp;</span>"
                End If
                If Trim(dtItemDtl.Rows(j).Item("PortofDischargeDescr")) <> "" Then
                    strValue &= "<span class='" & IIf(Trim(dtItemDtl.Rows(j).Item("PortofDischargeID")) <> Trim(dtHdr.Rows(0).Item("PortDischargeID")), "ErrorMessage", "questext2") & " XXSmall'>To " & Trim(dtItemDtl.Rows(j).Item("PortofDischargeDescr")) & "&nbsp;</span>"
                End If
                If Trim(dtItemDtl.Rows(j).Item("ShipModeDescr")) <> "" Then
                    strValue &= "<span class='" & IIf(Trim(dtItemDtl.Rows(j).Item("ShipModeID")) <> Trim(dtHdr.Rows(0).Item("ShipViaID")), "ErrorMessage", "questext2") & " XXSmall'>Via " & Trim(dtItemDtl.Rows(j).Item("ShipModeDescr")) & "&nbsp;</span>"
                End If
                Response.Write("<td " & strTooltip & " align='left' valign='top' class='BorderRight BorderTop BorderRight'>")
                Response.Write(strValue)
                Response.Write("&nbsp;</td>")

                'Remove
                Response.Write("<td width='1%' nowrap align='center' valign='middle' class='BorderRightSilver BorderTop'>")
                Response.Write("<input type=checkbox id=chkRemove name=chkRemove " & IIf(intMode > 0 And intSailedOut = 0, "", " disabled ") & " value='" & Trim(dtItemDtl.Rows(j).Item("pRowID")) & "|" & Trim(dtItemDtl.Rows(j).Item("IIPONo")) & "' />")
                Response.Write("</td>")

                Response.Write("</tr>")

                strPOID = Trim(dtItemDtl.Rows(j).Item("PORowID"))
            Next
            ' -- Put Grand Total ------------------------------------------------
            Response.Write("<tr class='yellow'>")
            Response.Write("<td nowrap colspan='5' align='right' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2 Bold XXSmall'>&nbsp;Summary:&nbsp;</td>")

            'Ordered Qty
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>")
            Response.Write("<input type='text' id='txtGOrderQty' name='txtGOrderQty' value='" & Format(dblOrderQty, "##0") & "' readonly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;text-align:right' />")
            Response.Write("</td>")

            ' Planned Qty
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>")
            Response.Write("<input type='text' id='txtGPlannedTD' name='txtGPlannedTD' value='" & Format(dblPlannedTD, "##0") & "' readonly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;text-align:right' />")
            Response.Write("</td>")

            'Bal To Ship(Qty)
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>")
            Response.Write("<input type='text' id='txtGOrderQty' name='txtGOrderQty' value='" & Format(dblBaltoShip, "##0") & "' readonly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;text-align:right' />")
            Response.Write("</td>")

            ' Plan Now Qty
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>")
            Response.Write("<input type='text' id='txtGShippedQty' name='txtGShippedQty' value='" & Format(dblShippedQty, "##0") & "' readonly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;text-align:right' />")
            Response.Write("</td>")

            ' CBM per piece
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>")
            Response.Write("<input type='text' id='txtGCBMPerUnit' name='txtGCBMPerUnit' value='" & Format(dblCBMPerUnit, "##0.###") & "' readonly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;text-align:right' />")
            Response.Write("</td>")

            ' Master CBM per piece
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>")
            Response.Write("<input type='text' id='txtGOPCBMPerUnit' name='txtGOPCBMPerUnit' value='" & Format(dblOPCBMPerUnit, "##0.###") & "' readonly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;text-align:right' />")
            Response.Write("</td>")

            ' Total Master CBM
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>")
            Response.Write("<input type='text' id='txtGTtlOPCBMPerUnit' name='txtGTtlOPCBMPerUnit' value='" & Format(dblOPCBMPerUnit, "##0.###") & "' readonly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;text-align:right' />")
            Response.Write("</td>")

            ' Weight per piece
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>")
            Response.Write("<input type='text' id='txtGWtPerUnit' name='txtGWtPerUnit' value='" & Format(dblWtPerUnit, "##0.###") & "' readonly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;text-align:right' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='10' align='left' valign='top' class='BorderRightSilver BorderTop questext2 Bold XXSmall'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------
            Response.Write("</table></td></tr>")
            Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Public Sub FillAWBGrid()
            If dtHdr.Rows(0).Item("pRowID") = "" Or intEntryMode = 0 Then Exit Sub

            Dim intLoop, intCount, intPOCount, dblL1Pcs, dblL1Cartons, dblL1Loaded, dblL0Pcs, dblL0Cartons, dblL0Loaded, dblL0BalanceToLoad As Integer
            Dim dblL1CBM, dblL1Wt, dblL0CBM, dblL0Wt As Double
            Dim strQry, strItemBody, strTooltip, strPOID, strValue2 As String
            Dim dtInvoiceDtl As DataTable

            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "BL_AWB")
            ' == Put Table Title ======================================================================================
            Response.Write("<table name='exHdrBL_AWB' id='exHdrBL_AWB' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='20'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "BL_AWB" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgBL_AWB' id='exImgBL_AWB' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='96%' colspan='2' align='left' valign='middle' class='BorderTopSilver questext2 Bold SmallCap'>")
            Response.Write("&nbsp;<a id='BL_AWB' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "BL_AWB" & Chr(34) & ")'>")
            Response.Write("" & IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "Airway Bill", "Bill of Lading") & " Details")
            If dtAWBDtl.Rows.Count > 0 Then Response.Write(" [" & Format(dtAWBDtl.Rows.Count, "##,##0") & "]")
            Response.Write("&nbsp;</td>")
            Response.Write("<td id='exBL_AWB' name='exBL_AWB' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightWhite questext2'>")
            If intMode > 0 And intSailedOut = 0 Then
                If cboShipVia.Items.Count > 0 And (cboLR.Items.Count > 0 Or CommonFxn.User.ContactType > 0) Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")'/>")
                Response.Write("<input id='btnAddAWBDtl' class='InputTopButton AncHomePage XXSmall' type='button' value='Add' onclick='javascript:OpenDtlHelp(" & Chr(34) & "AWB" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' name='btnAddAWBDtl'/>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "BL_AWB" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            Response.Write("<tr id='exBL_AWB' name='exBL_AWB' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' == Put Column Heading ===================================================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap valign=middle align=center colspan='3' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>" & IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "AWB", "BL") & " / Invoice</td>")
            Response.Write("<td nowrap valign=middle align=center colspan='6' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Logistics</td>")
            Response.Write("<td nowrap valign=middle align=center rowspan='2' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Invoice<br />Value</td>")
            Response.Write("<td nowrap valign=middle align=center colspan='2' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Shipping Bill</td>")
            Response.Write("<td  valign=middle align=center rowspan='2' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~61~34")) & "</td>")
            Response.Write("<td  valign=middle align=center rowspan='2' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~61~35")) & "</td>")
            Response.Write("<td width='1%' nowrap valign=middle align=center rowspan='2' class='silver bold XXSmall BorderTopWhite'>Remove</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td nowrap valign=middle align=center colspan='2' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Number</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Date</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>No. of<br />Pieces</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Carton<br />Series</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>No. of<br />Cartons</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Cartons<br />Loaded</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>CBM</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Gross<br />Weight</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Number</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Date</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            ' == Put Details ==========================================================================================
            dblL0Pcs = 0 : dblL0Cartons = 0 : dblL0Loaded = 0 : dblL0BalanceToLoad = 0 : dblL0CBM = 0 : dblL0Wt = 0
            For intLoop = 0 To dtAWBDtl.Rows.Count - 1
                ' -- Load Invoice details of AWB ------------------------------------
                strQry = " Select IHdr.pRowID, IHdr.InvNo, IHdr.InvDt, iHdr.vInvoiceValue, " & _
                    " Currency = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                    " ISNULL(IHdr.CartonSeries,'') as CartonSeries, " & _
                    " IHdr.TotalNoCarton, IHdr.TotalCBM, IHdr.TotalGrossWt, " & _
                    " IHdr.SBNo, IHdr.SBDate, IHdr.EPCopyReceiptDate,IHdr.GSPCelarixSubmissionDate, " & _
                    " ISNULL((Select Sum(ShippedQty) from InvoicePODtl " & _
                    "       Where InvoicePODtl.InvHdrID=IHdr.pRowID),0) as NoOfPieces, " & _
                    " ISNULL((Select Sum(vcd.NoOfCarton) From InvoicePack iPack " & _
                    "       Inner join VesselContainerCartonsDtl vcd On vcd.InvoicePackRowID = ipack.prowid " & _
                    " 	    Where iPack.InvhdrID = IHdr.pRowID),0) as LoadedCartons, " & _
                    " 0 As RemoveFlag " & _
                    " From InvoiceHdr IHdr " & _
                    " Left Join GenMst GenC On GenC.pGenRowID = IHdr.CurrencyID " & _
                    " Where IHdr.AWBNo = '" & dtAWBDtl.Rows(intLoop).Item("pRowID") & "' "
                Dataset = CommonFxn.GetData(strQry)
                dtInvoiceDtl = Dataset.Tables(0)
                ' -------------------------------------------------------------------

                ' -- Put AWB Group Header -------------------------------------------
                Response.Write("<tr class='yellow' style='height:26'>")
                ' AWB No.
                Response.Write("<td colspan='2' nowrap align='left' valign='bottom' class='BorderRight questext2'>")
                Response.Write(IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "AWB", "BL") & ":&nbsp;")
                Response.Write("<a class='AncHomePage' href='javascript:OpenDtlHelp(" & Chr(34) & "AWB" & Chr(34) & "," & Chr(34) & Trim(dtAWBDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")'>")
                Response.Write(Replace(Trim(dtAWBDtl.Rows(intLoop).Item("AWBNo")), "'", "&#39;"))
                If Trim(dtAWBDtl.Rows(intLoop).Item("HAWBNo")) <> "" Then Response.Write(" (" & Replace(Trim(dtAWBDtl.Rows(intLoop).Item("HAWBNo")), "'", "&#39;") & ")")
                Response.Write("<input id='hdAWBpRowID' name='hdAWBpRowID' type='hidden' value='" & Trim(dtAWBDtl.Rows(intLoop).Item("pRowID")) & "'>")
                Response.Write("</a>&nbsp;</td>")

                ' AWB Date
                Response.Write("<td nowrap width='1%' align='left' valign='bottom' class='BorderRight questext2'>")
                Response.Write("<a class='AncHomePage' href='javascript:OpenDtlHelp(" & Chr(34) & "AWB" & Chr(34) & "," & Chr(34) & Trim(dtAWBDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtAWBDtl.Rows(intLoop).Item("AWBDate"), intDtFormat, True))
                Response.Write("</a>&nbsp;</td>")

                'Customer
                Response.Write("<td colspan='4' nowrap align='left' valign='bottom' class='BorderRight questext2'>")
                Response.Write("Customer:&nbsp;")
                Response.Write("<a class='AncHomePage' href='javascript:OpenDtlHelp(" & Chr(34) & "AWB" & Chr(34) & "," & Chr(34) & Trim(dtAWBDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")'>")
                Response.Write(Replace(Trim(dtAWBDtl.Rows(intLoop).Item("CustomerDescr")), "'", "&#39;"))
                Response.Write("</a>&nbsp;</td>")

                'Vendor
                Response.Write("<td colspan='7' nowrap align='left' valign='bottom' class='BorderRight questext2'>")
                Response.Write(IIf(Val(dtAWBDtl.Rows(intLoop).Item("VendorTypeID")) > 90, "Company", "Vendor") & ":&nbsp;")
                Response.Write("<a class='AncHomePage' href='javascript:OpenDtlHelp(" & Chr(34) & "AWB" & Chr(34) & "," & Chr(34) & Trim(dtAWBDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")'>")
                Response.Write(Replace(Trim(dtAWBDtl.Rows(intLoop).Item("VendorDescr")), "'", "&#39;"))
                Response.Write("</a>&nbsp;</td>")

                'Remove
                Response.Write("<td width='1%' nowrap align='center' valign='bottom' class='XXSmall'>&nbsp;")
                If intMode > 0 And intSailedOut = 0 Then
                    Response.Write("<input type=checkbox id='chkAWBRemove' name='chkAWBRemove' value='" & Trim(dtAWBDtl.Rows(intLoop).Item("pRowID")) & "'>")
                End If
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
                ' -- End - AWB Group Header ----------------------------------------

                dblL1Pcs = 0 : dblL1Cartons = 0 : dblL1Loaded = 0 : dblL1CBM = 0 : dblL1Wt = 0
                For intCount = 0 To dtInvoiceDtl.Rows.Count - 1

                    ' -- Get PO Item Details --------------------------------------------
                    strQry = " Select PO.pRowID as POID, Convert(int, PO.POType) As POTypeID, Dtl.pRowID, Dtl.ShippedQty, " & _
                        " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(Hdr.ItemSet,'') As ItemSet, " & _
                        " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                        " ISNULL(PO.IIPONo,'') As IIPONo, " & _
                        " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                        " ISNULL(Hdr.ColorID,''), ISNULL(genClr.MainDescr,'') As ColorDescr, " & _
                        " UnitDescr = (Case When ISNULL(gdUnit.Abbrv,'') = '' Then ISNULL(gdUnit.MainDescr,'') Else ISNULL(gdUnit.Abbrv,'') End), " & _
                        " PO.Status As POStatus, Hdr.Status As POItemStatus " & _
                        " From InvoicePODtl Dtl " & _
                        " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.POItemHdrID   " & _
                        " Inner Join POHDR PO on PO.pRowID = Hdr.POID   " & _
                        " Left Join ItemMst DtlItm On DtlItm.pRowID = Hdr.ItemID  " & _
                        " Left join GenMst genClr On genClr.pGenRowID = Hdr.ColorID And genClr.GenID = '010' " & _
                        " Left join GenMst gdUnit On gdUnit.pGenRowID = Hdr.UnitID " & _
                        " Where Dtl.InvHdrID = '" & Trim(dtInvoiceDtl.Rows(intCount).Item("pRowID")) & "' " & _
                        " Order by IIPONo, Dtl.pRowID "
                    Dataset = CommonFxn.GetData(strQry)

                    intPOCount = 0 : strPOID = "" : strItemBody = ""
                    While intPOCount < Dataset.Tables(0).Rows.Count
                        strPOID = Trim(Dataset.Tables(0).Rows(intPOCount).Item("POID"))

                        If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                        strItemBody &= "<b>"

                        If Val(Dataset.Tables(0).Rows(intPOCount).Item("POStatus")) > 0 Then
                            strValue2 = FrontObject.PurchaseOrderStatus(Val(Dataset.Tables(0).Rows(intPOCount).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                            strItemBody &= "<span>" & strValue2 & "  &nbsp;</span>"
                        End If

                        If Trim(Dataset.Tables(0).Rows(intPOCount).Item("PONo")) <> "" Then
                            strItemBody &= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(Dataset.Tables(0).Rows(intPOCount).Item("POTypeID")) > 50, "76~31~16", "76~21~16"))) & " No.: " & Replace(Trim(Dataset.Tables(0).Rows(intPOCount).Item("PONo")), "'", "&#039;") & "<br>"
                        End If
                        strItemBody &= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(Dataset.Tables(0).Rows(intPOCount).Item("POTypeID")) > 50, "72~31~31", "72~21~21"))) & ": " & Trim(Dataset.Tables(0).Rows(intPOCount).Item("IIPONO")) & "<br />"
                        strItemBody &= "</b>"

                        Do While intPOCount < Dataset.Tables(0).Rows.Count
                            If strPOID <> Trim(Dataset.Tables(0).Rows(intPOCount).Item("POID")) Then Exit Do

                            If Dataset.Tables(0).Rows(intPOCount).Item("POItemStatus") > 0 Then
                                strValue2 = FrontObject.PurchaseOrderStatus(Val(Dataset.Tables(0).Rows(intPOCount).Item("POItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                                strItemBody &= "<span>" & strValue2 & "  &nbsp;</span>"
                            End If

                            strItemBody &= "<span class=XXSmall>" & _
                                IIf(Trim(Dataset.Tables(0).Rows(intPOCount).Item("CustomerItemRef")) <> "", Trim(Dataset.Tables(0).Rows(intPOCount).Item("CustomerItemRef")), IIf(Trim(Dataset.Tables(0).Rows(intPOCount).Item("ItemNo")) <> "", FrontObject.removeZeros(Dataset.Tables(0).Rows(intPOCount).Item("ItemNo"), 2), Trim(Dataset.Tables(0).Rows(intPOCount).Item("ItemSet"))))
                            If Trim(Dataset.Tables(0).Rows(intPOCount).Item("ColorDescr")) <> "" Then
                                strItemBody &= (" (" & Trim(Dataset.Tables(0).Rows(intPOCount).Item("ColorDescr")) & ") ")
                            End If
                            strItemBody &= "&nbsp;-&nbsp;" & Format(Dataset.Tables(0).Rows(intPOCount).Item("ShippedQty"), "##,##0") & ""
                            If Trim(Dataset.Tables(0).Rows(intPOCount).Item("UnitDescr")) <> "" Then
                                strItemBody &= "&nbsp;" & Trim(Dataset.Tables(0).Rows(intPOCount).Item("UnitDescr")) & " "
                            End If
                            strItemBody &= "<br /></span>"

                            intPOCount += 1
                        Loop
                    End While


                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(dtInvoiceDtl.Rows(intCount).Item("InvNo")), "'", "&#39;") & "&nbsp;" & "] " _
                        & "body=[" & strItemBody & "]'"
                    'strTooltip = ""
                    ' -------------------------------------------------------------------

                    ' -- Compute Summaries ----------------------------------------------
                    dblL1Pcs += dtInvoiceDtl.Rows(intCount).Item("NoOfPieces")
                    dblL1Cartons += dtInvoiceDtl.Rows(intCount).Item("TotalNoCarton")
                    dblL1Loaded += dtInvoiceDtl.Rows(intCount).Item("LoadedCartons")
                    dblL1CBM += dtInvoiceDtl.Rows(intCount).Item("TotalCBM")
                    dblL1Wt += dtInvoiceDtl.Rows(intCount).Item("TotalGrossWt")

                    dblL0Pcs += dtInvoiceDtl.Rows(intCount).Item("NoOfPieces")
                    dblL0Cartons += dtInvoiceDtl.Rows(intCount).Item("TotalNoCarton")
                    dblL0Loaded += dtInvoiceDtl.Rows(intCount).Item("LoadedCartons")
                    dblL0CBM += dtInvoiceDtl.Rows(intCount).Item("TotalCBM")
                    dblL0Wt += dtInvoiceDtl.Rows(intCount).Item("TotalGrossWt")
                    If dtAWBDtl.Rows(intLoop).Item("ContainerInfo") > 0 And dtInvoiceDtl.Rows(intCount).Item("TotalNoCarton") > dtInvoiceDtl.Rows(intCount).Item("LoadedCartons") Then
                        dblL0BalanceToLoad += (dtInvoiceDtl.Rows(intCount).Item("TotalNoCarton") - dtInvoiceDtl.Rows(intCount).Item("LoadedCartons"))
                    End If
                    ' -------------------------------------------------------------------

                    Response.Write("<tr>")

                    ' Sr No.
                    Response.Write("<td width='1%' nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write("&nbsp;&nbsp;" & (intCount + 1) & ".&nbsp;</td>")

                    ' Inv No.
                    Response.Write("<td " & strTooltip & " width='1%' nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoiceDtl.Rows(intCount).Item("pRowID")) & Chr(34) & ")'>")
                    Response.Write(Replace(Trim(dtInvoiceDtl.Rows(intCount).Item("InvNo")), "'", "&#39;"))
                    Response.Write("</a>&nbsp;</td>")

                    ' Inv Date
                    Response.Write("<td " & strTooltip & " width='1%' nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write("<a class='questions'  href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoiceDtl.Rows(intCount).Item("pRowID")) & Chr(34) & ")'>")
                    Response.Write(CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(intCount).Item("InvDt"), intDtFormat, True))
                    Response.Write("</a>&nbsp;</td>")

                    ' No. of Pcs
                    Response.Write("<td " & strTooltip & " nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write("<a class='questions'  href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoiceDtl.Rows(intCount).Item("pRowID")) & Chr(34) & ")'>")
                    Response.Write(Format(dtInvoiceDtl.Rows(intCount).Item("NoOfPieces"), "##,###"))
                    Response.Write("</a>&nbsp;</td>")

                    ' Carton Series
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write("<a class='questions'  href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoiceDtl.Rows(intCount).Item("pRowID")) & Chr(34) & ")'>")
                    Response.Write(Replace(Trim(dtInvoiceDtl.Rows(intCount).Item("CartonSeries")), "'", "&#39;"))
                    Response.Write("</a>&nbsp;</td>")

                    ' No. of Carton
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write("<a class='questions'  href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoiceDtl.Rows(intCount).Item("pRowID")) & Chr(34) & ")'>")
                    Response.Write(Format(dtInvoiceDtl.Rows(intCount).Item("TotalNoCarton"), "##,###"))
                    Response.Write("</a>&nbsp;</td>")

                    ' Loaded Cartons
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write(Format(dtInvoiceDtl.Rows(intCount).Item("LoadedCartons"), "##,###"))
                    Response.Write("&nbsp;</td>")

                    ' CBM
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write("<a class='questions'  href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoiceDtl.Rows(intCount).Item("pRowID")) & Chr(34) & ")'>")
                    Response.Write(Format(dtInvoiceDtl.Rows(intCount).Item("TotalCBM"), "##,###.###"))
                    Response.Write("</a>&nbsp;</td>")

                    ' Gross Weight
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write("<a class='questions'  href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoiceDtl.Rows(intCount).Item("pRowID")) & Chr(34) & ")'>")
                    Response.Write(Format(dtInvoiceDtl.Rows(intCount).Item("TotalGrossWt"), "##,###"))
                    Response.Write("</a>&nbsp;</td>")

                    ' Invoice Value
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write("<a class='questions'  href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoiceDtl.Rows(intCount).Item("pRowID")) & Chr(34) & ")'>")
                    Response.Write(Trim(dtInvoiceDtl.Rows(intCount).Item("Currency")) & " " & Format(dtInvoiceDtl.Rows(intCount).Item("vInvoiceValue"), "##,##0.00"))
                    Response.Write("</a>&nbsp;</td>")

                    ' SB No.
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write(Replace(Trim(dtInvoiceDtl.Rows(intCount).Item("SBNo")), "'", "&#39;"))
                    Response.Write("&nbsp;</td>")

                    ' SB Date
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    Response.Write(CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(intCount).Item("SBDate"), intDtFormat, True))
                    Response.Write("&nbsp;</td>")

                    ' EP Copy Receipt Date
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    If IsDBNull(dtInvoiceDtl.Rows(intCount).Item("EPCopyReceiptDate")) Then
                        Response.Write("Pending")
                    Else
                        Response.Write(CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(intCount).Item("EPCopyReceiptDate"), intDtFormat, True))
                    End If
                    Response.Write("&nbsp;</td>")

                    ' GSP/Celarix Submission Date
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                    If IsDBNull(dtInvoiceDtl.Rows(intCount).Item("GSPCelarixSubmissionDate")) Then
                        Response.Write("Pending")
                    Else
                        Response.Write(CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(intCount).Item("GSPCelarixSubmissionDate"), intDtFormat, True))
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Remove Checkbox
                    Response.Write("<td width='1%' nowrap align='left' valign='top' class='BorderTop questext2 XXSmall'>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                Next
                '--Disable AWBRemove Checkbox----------------------------------------
                Response.Write("<input id='hdAWBLoaded' name='hdAWBLoaded' type='hidden' value='" & dblL1Loaded & "'>")
                '--------------------------------------------------------------------

                ' -- Put AWB Group Footer -------------------------------------------
                If dtInvoiceDtl.Rows.Count > 1 Then
                    Response.Write("<tr>")
                    ' Sr No.
                    Response.Write("<td colspan='3' nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>")
                    Response.Write("&nbsp;Sub-Total for " & IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "AWB", "BL") & " No. " & Replace(Trim(dtAWBDtl.Rows(intLoop).Item("AWBNo")), "'", "&#39;") & ":")
                    Response.Write("&nbsp;</td>")

                    ' No. of Pcs
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>" & Format(dblL1Pcs, "##,###") & "&nbsp;</td>")

                    ' Carton Series
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>&nbsp;</td>")

                    ' No. of Carton
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>" & Format(dblL1Cartons, "##,###") & "&nbsp;</td>")

                    ' Loaded Cartons
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>" & Format(dblL1Loaded, "##,###") & "&nbsp;</td>")

                    ' CBM
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>" & Format(dblL1CBM, "##,###.###") & "&nbsp;</td>")

                    ' Gross Weight
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>" & Format(dblL1Wt, "##,###") & "&nbsp;</td>")

                    ' SB No.
                    Response.Write("<td colspan='6' nowrap align='left' valign='top' class='BorderTop questext2 Bold XXSmall'>&nbsp;</td>")

                    Response.Write("</tr>")
                End If
                ' -- End - AWB Group Footer ----------------------------------------
            Next
            ' =========================================================================================================

            ' -- Put Grand Total ------------------------------------------------
            Response.Write("<tr class='yellow'>")
            ' Sr No.
            Response.Write("<td nowrap colspan='3' align='left' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>&nbsp;Summary:&nbsp;</td>")

            ' No. of Pcs
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>" & Format(dblL0Pcs, "##,###") & "&nbsp;</td>")

            ' Carton Series
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>&nbsp;</td>")

            ' No. of Carton
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>" & Format(dblL0Cartons, "##,###") & "&nbsp;</td>")

            ' Loaded Cartons
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>" & Format(dblL0Loaded, "##,###") & "&nbsp;</td>")

            ' CBM
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>" & Format(dblL0CBM, "##,###.###") & "&nbsp;</td>")

            ' Gross Weight
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>" & Format(dblL0Wt, "##,###") & "&nbsp;</td>")

            ' SB No.
            Response.Write("<td colspan='6' nowrap align='left' valign='top' class='BorderTop questext2 Bold XXSmall'>&nbsp;")
            Response.Write("<input type='hidden' name='hdAWBCartons' id='hdAWBCartons' value='" & dblL0Cartons & "'>")
            Response.Write("<input type='hidden' name='hdContainerCartons' id='hdContainerCartons' value='" & dblL0Loaded & "'>")
            Response.Write("<input type='hidden' name='hdCartonsBalanceToLoad' id='hdCartonsBalanceToLoad' value='" & dblL0BalanceToLoad & "'>")
            Response.Write("</td>")

            Response.Write("</tr>")
            ' -- End - Summary -------------------------------------------------
            Response.Write("</table></td></tr>")
            Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Public Sub FillContainerGrid()

            If dtHdr.Rows(0).Item("pRowID") = "" Or intEntryMode = 0 Then Exit Sub

            Dim intLoop, intCount, dblL0Cartons As Integer
            Dim strQry, strAWBString, strInvoiceString As String
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Container")
            ' == Put Table Title ======================================================================================
            Response.Write("<table name='exHdrContainer' id='exHdrContainer' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='20'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Container" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgContainer' id='exImgContainer' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='96%' colspan='2' align='left' valign='middle' class='BorderTopSilver questext2 Bold SmallCap'>")
            Response.Write("&nbsp;<a id='Container' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Container" & Chr(34) & ")'>")
            Response.Write("Container Details")
            If dtContDtl.Rows.Count > 0 Then Response.Write(" [" & Format(dtContDtl.Rows.Count, "##,##0") & "]")
            Response.Write("&nbsp;</td>")
            Response.Write("<td id='exContainer' name='exContainer' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightWhite questext2'>")
            If intMode > 0 And intSailedOut = 0 Then
                If cboShipVia.Items.Count > 0 And (cboLR.Items.Count > 0 Or CommonFxn.User.ContactType > 0) Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")'/>")
                Response.Write("<input id='btnAddContainer' class='InputTopButton AncHomePage XXSmall' type='button' value='Add' onclick='javascript:OpenDtlHelp(" & Chr(34) & "CONT" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' name='btnAddContainer'/>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Container" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            Response.Write("<tr id='exContainer' name='exContainer' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' == Put Column Heading ===================================================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Sr.<br />No.</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Container</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Type</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>" & IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "Airway Bill", "Bill of Lading") & " Details</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Invoice Details</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>No. of<br />Cartons</td>")
            Response.Write("<td width='1%' nowrap valign=middle align=center class='silver bold XXSmall BorderTopWhite'>Remove</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            dblL0Cartons = 0
            For intLoop = 0 To dtContDtl.Rows.Count - 1
                ' -- Load AWB & Invoice Details -------------------------------------
                strQry = " Select iHdr.InvNo, awb.AWBNo + (Case awb.HAWBNo When '' Then '' Else ' (' + awb.HAWBNo +')' End) As AwbNo " & _
                    " From VesselContainerCartonsDtl vcc " & _
                    " Inner Join InvoicePack iPack on iPack.pRowID = vcc.InvoicePackRowID " & _
                    " Inner Join InvoiceHdr iHdr on iHdr.pRowID = iPack.InvHdrID " & _
                    " Inner Join VesselAWBDtl awb on awb.pRowID = iHdr.AWBNo " & _
                    " Where vcc.VesselContainerRowID = '" & Trim(dtContDtl.Rows(intLoop).Item("pRowID")) & "' " & _
                    " Group by iHdr.InvNo,  awb.AWBNo,  awb.HAWBNo " & _
                    " Order by AwbNo, InvNo "
                Dataset = CommonFxn.GetData(strQry)
                strAWBString = "" : strInvoiceString = ""
                For intCount = 0 To Dataset.Tables(0).Rows.Count - 1
                    If InStr(strAWBString, Dataset.Tables(0).Rows(intCount).Item("AwbNo")) < 1 Then
                        strAWBString &= IIf(Trim(strAWBString) = "", "", ", ") _
                            & Dataset.Tables(0).Rows(intCount).Item("AwbNo")
                    End If
                    If InStr(strInvoiceString, Dataset.Tables(0).Rows(intCount).Item("InvNo")) < 1 Then
                        strInvoiceString &= IIf(Trim(strInvoiceString) = "", "", ", ") _
                            & Dataset.Tables(0).Rows(intCount).Item("InvNo")
                    End If
                Next
                ' -------------------------------------------------------------------

                ' -- Compute Summaries ----------------------------------------------
                dblL0Cartons += dtContDtl.Rows(intLoop).Item("LoadedCartons")
                ' -------------------------------------------------------------------

                ' -- Put Container Details ------------------------------------------
                Response.Write("<tr>")

                ' Sr No.
                Response.Write("<td width='1%' nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("&nbsp;&nbsp;" & (intLoop + 1) & ".&nbsp;</td>")

                ' Container No.
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<a class='AncHomePage' href='javascript:OpenDtlHelp(" & Chr(34) & "CONT" & Chr(34) & "," & Chr(34) & Trim(dtContDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")'>")
                Response.Write(Replace(Trim(dtContDtl.Rows(intLoop).Item("ContainerNo")), "'", "&#39;"))
                Response.Write("<input id='hdContainerpRowID' name='hdContainerpRowID' type='hidden' value='" & Trim(dtContDtl.Rows(intLoop).Item("pRowID")) & "'>")
                Response.Write("</a>&nbsp;</td>")

                ' Container Type
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<a class='AncHomePage' href='javascript:OpenDtlHelp(" & Chr(34) & "CONT" & Chr(34) & "," & Chr(34) & Trim(dtContDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")'>")
                Response.Write(Replace(Trim(dtContDtl.Rows(intLoop).Item("ConTypeDescr")), "'", "&#39;"))
                Response.Write("</a>&nbsp;</td>")

                ' AWB No(s).
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<a class='AncHomePage' href='javascript:OpenDtlHelp(" & Chr(34) & "CONT" & Chr(34) & "," & Chr(34) & Trim(dtContDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")'>")
                Response.Write(Replace(Trim(strAWBString), "'", "&#39;"))
                Response.Write("</a>&nbsp;</td>")

                ' Inv No(s).
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<a class='AncHomePage' href='javascript:OpenDtlHelp(" & Chr(34) & "CONT" & Chr(34) & "," & Chr(34) & Trim(dtContDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")'>")
                Response.Write(Replace(Trim(strInvoiceString), "'", "&#39;"))
                Response.Write("</a>&nbsp;</td>")

                ' No. of Cartons
                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<a class='AncHomePage' href='javascript:OpenDtlHelp(" & Chr(34) & "CONT" & Chr(34) & "," & Chr(34) & Trim(dtContDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")'>")
                Response.Write(Format(dtContDtl.Rows(intLoop).Item("LoadedCartons"), "##,###"))
                Response.Write("</a>&nbsp;</td>")

                'Remove
                Response.Write("<td width='1%' nowrap align='center' valign='bottom' class='XXSmall BorderTop'>&nbsp;")
                If intMode > 0 And intSailedOut = 0 Then
                    Response.Write("<input type='checkbox' id='chkContainerRemove' name='chkContainerRemove' " _
                        & IIf(dtContDtl.Rows(intLoop).Item("LoadedOthersCartons") > 0, " disabled ", "") _
                        & " value='" & Trim(dtContDtl.Rows(intLoop).Item("pRowID")) & "' />")
                End If
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
                ' -- End - Container Details ----------------------------------------
            Next
            ' =========================================================================================================

            ' -- Put Grand Total ------------------------------------------------
            Response.Write("<tr class='yellow'>")
            Response.Write("<td nowrap colspan='5' align='left' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>&nbsp;Summary:&nbsp;</td>")
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 Bold XXSmall'>" & Format(dblL0Cartons, "##,##0") & "&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='top' class='BorderTop questext2 Bold XXSmall'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------
            Response.Write("</table></td></tr>")
            Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Public Sub DisplayVoyage()
            Dim strValue As String
            Dim intExShowNoShow As FrontCommon.FormContentShow
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Voyage")

            ' ---------------------- ETD (Origin), ETA (Origin), Berth (ETD-ETA) -----------------------
            Response.Write("<tr height='20'>")
            Response.Write("<td nowrap width='30px' align='left' valign='middle' class='BorderLeft BorderBottom'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Voyage" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgVoyage' id='exImgVoyage' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='2%' colspan='2' class='BorderRight BorderBottom questext2'>ETD<sup>*</sup>&nbsp;<sup>(A)</sup></td>")
            Response.Write("<td nowrap width='24%' class='BorderRight BorderBottom questext2'>")
            strValue = "checkDateInterval(this," & Chr(34) & "hdETD" & Chr(34) & ",1)"
            Response.Write(FrontObject.GetC1DateTextHTML("txtETD", "hdETD", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD")), , intMode > 0 And intVesselHasData = 0 And intSailedOut = 0, True, , , strValue, BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' class='BorderRight BorderBottom questext2'>ETA - Origin&nbsp;<sup>(B)</sup></td>")
            Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2'>")
            strValue = "checkDateInterval(this," & Chr(34) & "hdETAOrigin" & Chr(34) & ",0)"
            Response.Write(FrontObject.GetC1DateTextHTML("txtETAOrigin", "hdETAOrigin", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETAOrigin")), , intMode > 0 And intVesselHasData = 0 And intSailedOut = 0, , , , strValue, BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' class='BorderRight BorderBottom questext2'>Loading&nbsp;<sup>(A-B)</sup></td>")
            Response.Write("<td nowrap width='28%' colspan='2' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type='text' id='txtETAOriginDays' name='txtETAOriginDays' value='" & Format(dtHdr.Rows(0).Item("daysETAOrigin"), "#") & "' readonly  class='InputNoBorder questext2' style= 'text-align:right;width:60px' />&nbsp;days")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------------- ETA (Discharge), Voyage (ETA - ETD) ------------------------------- 
            Response.Write("<tr height='20' id='exVoyage' name='exVoyage' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='30px' align='left' valign='middle' class='BorderLeft BorderBottom'>&nbsp;</td>")
            Response.Write("<td nowrap width='2%' colspan='2' class='BorderRight BorderBottom questext2'>ETA&nbsp;<sup>(C)</sup></td>")
            Response.Write("<td nowrap width='24%' class='BorderRight BorderBottom questext2'>")
            strValue = "checkDateInterval(this," & Chr(34) & "hdETA" & Chr(34) & ",0)"
            Response.Write(FrontObject.GetC1DateTextHTML("txtETA", "hdETA", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETA")), , intMode > 0 And intSailedOut = 0 And CommonFxn.User.ContactType < 1, , , , strValue, BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' align='right' class='BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2'>&nbsp;</td>")

            Response.Write("<td nowrap width='1%' class='BorderRight BorderBottom questext2'>Voyage&nbsp;<sup>(C-A)</sup></td>")
            Response.Write("<td nowrap width='28%' colspan='2' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type='text' id='txtETADays' name='txtETADays' value='" & Format(dtHdr.Rows(0).Item("daysET"), "#") & "' readonly  class='InputNoBorder questext2' style='text-align:right;width:60px'>&nbsp;days")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------ 
            If intEntryMode = 0 Then Exit Sub
            ' ---------------------- In DC, Transport (InDC - ETA) ------------------------------------- 
            Response.Write("<tr height='20' id='exVoyage' name='exVoyage' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='30px' align='left' valign='middle' class='BorderLeft BorderBottom'>&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderBottom questext2'>In DC&nbsp;<sup>(D)</sup></td>")
            Response.Write("<td nowrap width='1%' align='right' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type='checkbox' name='chkDC' id='chkDC' value='1' " & IIf(intMode > 0 And CommonFxn.User.ContactType < 1, "", " disabled ") & "  " & IIf(IsDBNull(dtHdr.Rows(0).Item("InDCDate")), "", " checked ") & "  onclick='CheckClickDate(document.Form1.chkDC, document.Form1.txtInDC, " & Chr(34) & "hdInDC" & Chr(34) & ")'  TabIndex='5'/>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='24%' class='BorderRight BorderBottom questext2'>")
            strValue = "checkDateInterval(this," & Chr(34) & "hdInDC" & Chr(34) & ",0)"
            Response.Write(FrontObject.GetC1DateTextHTML("txtInDC", "hdInDC", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InDCDate")), , intMode > 0 And CommonFxn.User.ContactType < 1, , , , strValue, BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' align='right' class='BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2'>&nbsp;</td>")

            Response.Write("<td nowrap width='1%' class='BorderRight BorderBottom questext2'>Transport&nbsp;<sup>(D-C)</sup></td>")
            Response.Write("<td nowrap width='28%' colspan='2' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtDCDays' name='txtDCDays' id='txtDCDays' type='text' value='" & Format(dtHdr.Rows(0).Item("daysETA"), "#") & "' readonly  class='InputNoBorder questext2' style= 'text-align:right;width:60px' />&nbsp;days")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------ 

            ' ---------------------- In Store, Deliver (InStore - ETA) ---------------------------------
            Response.Write("<tr height='20' id='exVoyage' name='exVoyage' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='30px' align='left' valign='middle' class='BorderLeft BorderBottom'>&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderBottom questext2'>In Store&nbsp;<sup>(E)</sup></td>")
            Response.Write("<td nowrap width='1%' align='right' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type='checkbox' TabIndex='8' name='chkStore' id='chkStore' value='1' " & IIf(intMode > 0 And CommonFxn.User.ContactType < 1, "", " disabled ") & "  " & IIf(IsDBNull(dtHdr.Rows(0).Item("ActETA")), "", " checked ") & "  onclick='CheckClickDate(document.Form1.chkStore, document.Form1.txtInStore, " & Chr(34) & "hdInStore" & Chr(34) & ")' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='24%' class='BorderRight BorderBottom questext2'>")
            strValue = "checkDateInterval(this," & Chr(34) & "hdInStore" & Chr(34) & ",0)"
            Response.Write(FrontObject.GetC1DateTextHTML("txtInStore", "hdInStore", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ActETA")), , intMode > 0 And CommonFxn.User.ContactType < 1, , , , strValue, BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' align='right' class='BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td nowrap width='28%' class='BorderRight BorderBottom questext2'>&nbsp;</td>")

            Response.Write("<td nowrap width='1%' class='BorderRight BorderBottom questext2'>Delivery&nbsp;<sup>(E-D)</sup></td>")
            Response.Write("<td nowrap width='28%' colspan='2' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input id='txtInStoreDays' style= 'text-align:right;width:60px' name='txtInStoreDays' type='text' value='" & Format(dtHdr.Rows(0).Item("daysDC"), "#") & "' readonly  class='InputNoBorder questext2'   />&nbsp;days")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------ 

        End Sub
        Public Sub DisplayRemarks()
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Remarks")
            '================= Remarks =============================================================
            Response.Write("<table name='exHdrRemarks' id='exHdrRemarks' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Remarks" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgRemarks' id='exImgRemarks' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Remarks' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Remarks" & Chr(34) & ")'>Remarks")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            If (intMode > 0 And intSailedOut = 0) And cboShipVia.Items.Count > 0 And (cboLR.Items.Count > 0 Or CommonFxn.User.ContactType > 0) Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Remarks" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exRemarks' id='exRemarks' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' style='padding-right:6px;' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<TEXTAREA id='txtRemarks' name='txtRemarks' rows='6' " & IIf(intMode > 0 And intSailedOut = 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,250)' TabIndex='24'>" & Replace(Trim(dtHdr.Rows(0).Item("Remarks")), "'", "&#39;") & "</TEXTAREA>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Remarks =======================================================
        End Sub
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry As String
            Dim blnHdrDirty, blnInitialDtlDirty, blnAWBDtlDirty, blnContDtlDirty As Boolean
            Dim intLoop As Integer
            Dim dsVal As DataSet

            ' -- Get Form Values to Datatables -------------------------
            blnHdrDirty = GetHeaderDetails()
            If intEntryMode = 1 Then
                blnAWBDtlDirty = GetAWBDetails()
                blnContDtlDirty = GetContainerDetails()
            Else
                blnInitialDtlDirty = GetInitialItemDetails()
            End If
            '-----------------------------------------------------------

            ' -- Server side Validations -------------------------------
            strQry = " Select pRowID from VesselHeader " & _
                " Where VesselDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("VesselDescr")), "'", "''") & "' " & _
                "       And ShipViaID = '" & Trim(dtHdr.Rows(0).Item("ShipViaID")) & "' " & _
                "       And PortLoadingID = '" & Trim(dtHdr.Rows(0).Item("PortLoadingID")) & "' " & _
                "       And PortDischargeID = '" & Trim(dtHdr.Rows(0).Item("PortDischargeID")) & "' " & _
                "       And ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"), intDtFormat), intDtFormat) & " " & _
                "       And pRowID <> '" & strpRowID & "' "
            dsVal = CommonFxn.GetData(strQry)

            If dsVal.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Current Consolidation already exists!")
                Exit Sub
            End If
            ' ----------------------------------------------------------

            ' -- Begin Trans -------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            '-- Save Header Information --------------------------------
            If blnHdrDirty Then
                If strpRowID = "" Then
                    strpRowID = CommonFxn.GenerateNewID("VesselHeader")
                    strQry = "Insert into VesselHeader ( pRowID, LocID, " & _
                        " VesselDescr, LRTeamID, ShipViaID, PortLoadingID, PortDischargeID, " & _
                        " ETAOrigin, ETD, ETA, ActETD, ActETA, InDCDate, ServiceProviderID, Remarks, " & _
                        " recEnable, recDirty, recAddUser, recUser ) " & _
                        " Values ( '" & Trim(strpRowID) & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("VesselDescr")), "'", "''") & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("LRTeamID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("LRTeamID")) & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ShipViaID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ShipViaID")) & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("PortLoadingID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("PortLoadingID")) & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("PortDischargeID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("PortDischargeID")) & "'") & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETAOrigin"), intDtFormat), intDtFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"), intDtFormat), intDtFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETA"), intDtFormat), intDtFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ActETD"), intDtFormat), intDtFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ActETA"), intDtFormat), intDtFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InDCDate"), intDtFormat), intDtFormat) & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ServiceProviderID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ServiceProviderID")) & "'") & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("Remarks")), "'", "''") & "', " & _
                        " 1, 1, '" & Trim(CommonFxn.User.ID) & "', '" & Trim(CommonFxn.User.ID) & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "Vessel Header") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert the header record!")
                        Exit Sub
                    End If
                Else
                    strQry = " Update VesselHeader set " & _
                        " VesselDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("VesselDescr")), "'", "''") & "', " & _
                        " LRTeamID = " & IIf(Trim(dtHdr.Rows(0).Item("LRTeamID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("LRTeamID")) & "'") & ", " & _
                        " ShipViaID = " & IIf(Trim(dtHdr.Rows(0).Item("ShipViaID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ShipViaID")) & "'") & ", " & _
                        " PortLoadingID = " & IIf(Trim(dtHdr.Rows(0).Item("PortLoadingID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("PortLoadingID")) & "'") & ", " & _
                        " PortDischargeID = " & IIf(Trim(dtHdr.Rows(0).Item("PortDischargeID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("PortDischargeID")) & "'") & ", " & _
                        " ETAOrigin = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETAOrigin"), intDtFormat), intDtFormat) & ", " & _
                        " ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"), intDtFormat), intDtFormat) & ", " & _
                        " ETA = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETA"), intDtFormat), intDtFormat) & ", " & _
                        " ActETD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ActETD"), intDtFormat), intDtFormat) & ", " & _
                        " ActETA = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ActETA"), intDtFormat), intDtFormat) & ", " & _
                        " InDCDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InDCDate"), intDtFormat), intDtFormat) & ", " & _
                        " ServiceProviderID = " & IIf(Trim(dtHdr.Rows(0).Item("ServiceProviderID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ServiceProviderID")) & "'") & ", " & _
                        " Remarks = '" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Header ", "Vessel Header") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update the header record!")
                        Exit Sub
                    End If
                End If
            End If
            '-- End Header --------------------------------------------

            '-- Save Initial Detail Information -----------------------
            If blnInitialDtlDirty Then
                If Not SaveInitialItemDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            If intEntryMode = 0 Then
                If Not GetAndInsertInitialPOItems() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            '-- End Initial Detail ------------------------------------

            '-- Remove AWB---------------------------------------------
            If blnAWBDtlDirty Then
                If Not RemoveAWBDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            '-- End AWB------------------------------------------------

            '-- Remove Container---------------------------------------
            If blnContDtlDirty Then
                If Not RemoveContainerDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            '-- End Container-------------------------------------------

            '-- Update PO Status --------------------------------------
            If intSailedOut = 0 And Not IsDBNull(dtHdr.Rows(0).Item("ActETD")) Then
                UpdatePOStatus()
            End If
            '-- End PO Status Updation ---------------------------------
            POFxn.UpdateShipValue(strpRowID, 3)

            CommonFxn.ExecuteQuery("Commit Tran")

            '-- Linking Invoice - Move to AWB --------------------------
            If Trim(strInvoiceRowID) <> "" Then
                Response.Redirect("" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/InvoiceToVessel.aspx?OptionID=" & Trim(strOptionID) & "&InvoiceHdrID=" & Trim(strInvoiceRowID) & "&VesselID=" & Trim(strpRowID) & "")
                Exit Sub
            End If
            '-----------------------------------------------------------

            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Get Vessel Header "
        Private Function GetHeaderDetails() As Boolean
            Dim blnDirty As Boolean
            '' -- Get Header Information ----------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VesselDescr", Trim(Request("txtVessel")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LRTeamID", Trim(cboLR.SelectedValue), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShipViaID", Trim(cboShipVia.SelectedValue), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PortLoadingID", Trim(Request("hdLoadingID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PortofLoading", Trim(Request("txtLoading")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PortofDischarge", Trim(Request("txtDischarge")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PortDischargeID", Trim(Request("hdDischargeID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ETAOrigin", Trim(Request("txtETAOrigin")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ETD", Trim(Request("txtETD")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ETA", Trim(Request("txtETA")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ActETD", Trim(Request("txtSailedOut")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ActETA", Trim(Request("txtInStore")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Trim(Request("txtRemarks")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InDCDate", Trim(Request("txtInDC")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ServiceProviderID", Trim(Request("hdServiceProviderID")), blnDirty, )
            ''--------------------------------------------------------------
            Return blnDirty
        End Function
#End Region


#Region " Get & Save Initial Consolidation Details "
        Private Function SaveInitialItemDetails() As Boolean
            Dim i As Integer
            Dim strQry As String

            For i = 0 To dtItemDtl.Rows.Count - 1
                If Trim(dtItemDtl.Rows(i).Item("pRowID")) <> "" Then
                    If dtItemDtl.Rows(i).Item("RemoveFlag") = 0 Then   ' Update
                        strQry = "Update VesselPOItemDtl set " & _
                            " ShippedQty = " & Val(dtItemDtl.Rows(i).Item("ShippedQty")) & ", " & _
                            " CBMPerUnit = " & Val(dtItemDtl.Rows(i).Item("CBMPerUnit")) & ", " & _
                            " WtPerUnit = " & Val(dtItemDtl.Rows(i).Item("WtPerUnit")) & ", " & _
                            " recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtItemDtl.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry, dtItemDtl.Rows(i).Item("pRowID"), "Updation", "VesselPOItemDtl") < 0 Then
                            ErrorCode2Msg("Could not Update PO Item Detail record!")
                            Return False
                        End If
                    Else                                            ' Delete
                        strQry = "Delete VesselPOItemDtl " & _
                            " Where pRowID='" & Trim(dtItemDtl.Rows(i).Item("pRowID")) & "'"
                        If CommonFxn.ExecuteQuery(strQry, dtItemDtl.Rows(i).Item("pRowID"), "Deletion of VesselPOItemDtl", "Vessel") < 0 Then
                            ErrorCode2Msg("Could not PO Item Detail record!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetInitialItemDetails() As Boolean
            Dim intCounter As Integer
            Dim arr(), arrRow() As String
            Dim drDetail() As DataRow

            arrRow = Split(Trim(Request("hdDtlValues")), "|~!")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 6 Then ReDim Preserve arr(5)
                drDetail = dtItemDtl.Select("pRowID='" & Trim(arr(0)) & "' ")

                If drDetail.Length > 0 Then
                    If drDetail(0).Item("ShippedQty") <> Val(arr(2)) _
                        Or drDetail(0).Item("CBMPerUnit") <> Val(arr(3)) _
                        Or drDetail(0).Item("WtPerUnit") <> Val(arr(4)) _
                        Or drDetail(0).Item("RemoveFlag") <> Val(arr(5)) Then

                        drDetail(0).Item("ShippedQty") = Val(arr(2))
                        drDetail(0).Item("CBMPerUnit") = Val(arr(3))
                        drDetail(0).Item("WtPerUnit") = Val(arr(4))
                        drDetail(0).Item("RemoveFlag") = Val(arr(5))
                        GetInitialItemDetails = True
                    End If
                End If
            Next
        End Function
        Private Function GetAndInsertInitialPOItems() As Boolean
            Dim intLoop As Integer
            Dim strQry, strpNewRowID, strPOItem, arrPOItemIds(), arr() As String
            Dim colSample As Collection

            strPOItem = Trim(Request("hdAddPOItemID"))
            If Trim(strPOItem) = "" Then Return True

            arrPOItemIds = strPOItem.Split("|")
            If IsNothing(arrPOItemIds) Then Return True

            For intLoop = 0 To arrPOItemIds.Length - 1
                arr = Split(Trim(arrPOItemIds(intLoop)), "~")
                If arr.Length < 2 Then ReDim Preserve arr(1)
                If Trim(arr(0)) <> "" Then
                    strpNewRowID = CommonFxn.GenerateNewID("VesselPOItemDtl")
                    colSample = POFxn.GetPOValues(Trim(arr(0)))

                    'strQry = " Insert into VesselPOItemDtl ( pRowID, LocID, VesselHdrID, POItemHdrRowID, " & _
                    '    " ShippedQty, CBMPerUnit, WtPerUnit, recAddUser, recUser ) " & _
                    '    " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    '    " '" & strpRowID & "', '" & Trim(arr(0)) & "', " & Val(arr(1)) & ", " & _
                    '    " " & colSample.Item("CBM") & ", " & _
                    '    " " & colSample.Item("Weight") & ", " & _
                    '    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"

                    'By Ashish

                    strQry = " Insert into VesselPOItemDtl ( pRowID, LocID, VesselHdrID, POItemHdrRowID, " & _
                        " ShippedQty, CBMPerUnit, WtPerUnit, recAddUser, recUser ) " & _
                        " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strpRowID & "', '" & Trim(arr(0)) & "', " & Val(arr(1)) & ", " & _
                        " " & colSample.Item("CBM") & ", " & _
                        " " & colSample.Item("Weight") & ", " & _
                        " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpNewRowID, "Insertion", "VesselPOItemDtl") < 0 Then
                        ErrorCode2Msg("Could not Insert PO Item Detail record!")
                        Return False
                    End If
                End If
            Next
            Return True
        End Function
#End Region

#Region " Get & Remove BL / AWB Details "
        Private Function RemoveAWBDetails() As Boolean
            Dim i As Integer
            For i = 0 To dtAWBDtl.Rows.Count - 1
                If Val(dtAWBDtl.Rows(i).Item("RemoveFlag")) = 1 Then
                    If Not POFxn.RemoveAWB(dtAWBDtl.Rows(i).Item("pRowID")) Then
                        ErrorCode2Msg("Could not Delete BL / AWB record(s)!")
                        Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetAWBDetails() As Boolean
            Dim intCounter As Integer
            Dim arrRow(), arr() As String
            Dim drDetail() As DataRow

            If Trim(Request("hdAWBDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdAWBDtl")), "|~!")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 2 Then ReDim Preserve arr(1)
                drDetail = dtAWBDtl.Select("pRowID='" & Trim(arr(0)) & "' ")
                If drDetail.Length > 0 Then
                    drDetail(0).Item("RemoveFlag") = Val(arr(1))
                    GetAWBDetails = True
                End If
            Next
        End Function
#End Region

#Region " Get & Remove Container Details "
        Private Function RemoveContainerDetails() As Boolean
            Dim i As Integer
            For i = 0 To dtContDtl.Rows.Count - 1
                If Val(dtContDtl.Rows(i).Item("RemoveFlag")) = 1 Then
                    If Not POFxn.RemoveContainer(Trim(dtContDtl.Rows(i).Item("pRowID"))) Then
                        ErrorCode2Msg("Could not Delete Container Header record!")
                        Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetContainerDetails() As Boolean
            Dim intCounter As Integer
            Dim arrRow(), arr() As String
            Dim drDetail() As DataRow

            If Trim(Request("hdContainerDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdContainerDtl")), "|~!")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 2 Then ReDim Preserve arr(1)
                drDetail = dtContDtl.Select("pRowID='" & Trim(arr(0)) & "' ")
                If drDetail.Length > 0 Then
                    drDetail(0).Item("RemoveFlag") = Val(arr(1))
                    GetContainerDetails = True
                End If
            Next
        End Function
#End Region

#Region " Update PO Status "
        Private Function UpdatePOStatus() As Boolean
            Dim strQry, strSelect, strJoin As String
            Dim intLoop As Integer
            strSelect = ""
            strJoin = ""

            ' If condition added by Mohit on 24 Nov 2014 to support coditional closing of PO
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~53")) = 1 Then
                strJoin = " Inner Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                  " Inner Join POTnA On POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.recEnable = 1"
                strSelect = ", POTnA.ActualDt"
            End If

            ' ----------- Fetch PO Item that can be closed ---------------------------
            strQry = "Select POItemHdr.pRowID " & strSelect & _
                  " From POItemHdr " & _
                  " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID And (Convert(int,POHdr.Status) < 50 Or Convert(int,POHdr.Status) >= 70) " & _
                  " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                  " " & strJoin & _
                  " Where POItemHdr.Status < 50 " & _
                  "       And POItemHdr.pRowID in (Select iItem.POItemHdrID " & _
                  "           From VesselAWBDtl AWB " & _
                  "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                  "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                  "           Where AWB.VesselHdrID = '" & strpRowID & "') " & _
                  "       And (POItemHdr.Qty * (Convert(smallmoney,100-cust.ShortageAllowed)/100)) " & _
                  "               <= ISNULL((Select Sum(invItem.ShippedQty) From InvoicePODtl invItem " & _
                  "                           Inner Join InvoiceHdr invHdr on invHdr.pRowID = invItem.InvHdrID " & _
                  "                           Inner Join VesselAWBDtl invAWB on invAWB.pRowID = invHdr.AWBNo " & _
                  "                           Inner Join VesselHeader vslHdr on vslHdr.pRowID = invAWB.VesselHdrID And vslHdr.ActETD is not null " & _
                  "                           Where invItem.PoItemHdrID = PoItemHdr.pRowID),0) "
            Dataset = CommonFxn.GetData(strQry)

            ' If condition added by Mohit on 24 Nov 2014 to support coditional closing of PO
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~53")) = 1 Then
                If Not IsNothing(Dataset.Tables(0)) AndAlso Dataset.Tables(0).Select("ActualDt is null").Length > 0 Then Return False
            End If
            ' ------------------------------------------------------------------------

            ' ----------- Mark PO Item(s) as Closed ---------------------------------
            strQry = "Update POItemHdr Set Status = 65 " & _
                " From POItemHdr " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID And (Convert(int,POHdr.Status) < 50 Or Convert(int,POHdr.Status) >= 70) " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Where POItemHdr.Status < 50 " & _
                "       And POItemHdr.pRowID in (Select iItem.POItemHdrID " & _
                "           From VesselAWBDtl AWB " & _
                "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                "           Where AWB.VesselHdrID = '" & strpRowID & "') " & _
                "       And (POItemHdr.Qty * (Convert(smallmoney,100-cust.ShortageAllowed)/100)) " & _
                "               <= ISNULL((Select Sum(invItem.ShippedQty) From InvoicePODtl invItem " & _
                "                           Inner Join InvoiceHdr invHdr on invHdr.pRowID = invItem.InvHdrID " & _
                "                           Inner Join VesselAWBDtl invAWB on invAWB.pRowID = invHdr.AWBNo " & _
                "                           Inner Join VesselHeader vslHdr on vslHdr.pRowID = invAWB.VesselHdrID And vslHdr.ActETD is not null " & _
                "                           Where invItem.PoItemHdrID = PoItemHdr.pRowID),0) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' ------------------------------------------------------------------------

            ' ----------- Update PO Item(s) Mod Log ----------------------------------
            If Not IsNothing(Dataset.Tables(0)) Then
                For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                    If (POFxn.InsertModLog("048", Dataset.Tables(0).Rows(intLoop).Item("pRowID"), "POItemHdr", "PO Item Status changed to Closed")) < 0 Then Return False
                Next
            End If
            ' ------------------------------------------------------------------------

            ' ----------- Fetch POs That has all its Items Closed --------------------
            strQry &= " Select POHdr.pRowID  " & _
                " From POHdr  " & _
                " Where (Convert(int,POHdr.Status) < 50 Or Convert(int,POHdr.Status) >= 70) " & _
                "       And POHdr.pRowID in (Select POItemHdr.POID " & _
                "           From VesselAWBDtl AWB " & _
                "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                "           Inner join POItemHdr On POItemHdr.pRowID = iItem.POItemHdrID " & _
                "           Where POItemHdr.POID = POHdr.pRowID And AWB.VesselHdrID = '" & strpRowID & "') " & _
                "       And ISNULL((Select Count(*) From POItemHdr POItem " & _
                "           Where POItem.POID = POHdr.pRowID And POItem.Status < 50),0) <= 0 "
            Dataset = CommonFxn.GetData(strQry)
            ' ------------------------------------------------------------------------

            ' ----------- Mark PO(s) as Closed ---------------------------------------
            strQry = "Update POHdr set Status = '65' " & _
                " From POHdr  " & _
                " Where (Convert(int,POHdr.Status) < 50 Or Convert(int,POHdr.Status) >= 70) " & _
                "       And POHdr.pRowID in (Select POItemHdr.POID " & _
                "           From VesselAWBDtl AWB " & _
                "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                "           Inner join POItemHdr On POItemHdr.pRowID = iItem.POItemHdrID " & _
                "           Where POItemHdr.POID = POHdr.pRowID And AWB.VesselHdrID = '" & strpRowID & "') " & _
                "       And ISNULL((Select Count(*) From POItemHdr POItem " & _
                "           Where POItem.POID = POHdr.pRowID And POItem.Status < 50),0) <= 0 "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' ------------------------------------------------------------------------

            ' ----------- Update PO(s) Mod Log ---------------------------------------
            If Not IsNothing(Dataset.Tables(0)) Then
                For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                    If (POFxn.InsertModLog("028", Dataset.Tables(0).Rows(intLoop).Item("pRowID"), "POHdr", "PO Status changed to Closed")) < 0 Then Return False
                Next
            End If
            ' ------------------------------------------------------------------------

            Return True
        End Function
        Private Function UpdatePOStatusV1() As Boolean
            Dim strQry As String
            strQry = "Update POItemHdr Set Status = 65 " & _
                " From POItemHdr " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID And Convert(int,POHdr.Status) < 50 " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Where POItemHdr.Status < 50 " & _
                "       And POItemHdr.pRowID in (Select iItem.POItemHdrID " & _
                "           From VesselAWBDtl AWB " & _
                "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                "           Where AWB.VesselHdrID = '" & strpRowID & "') " & _
                "       And (POItemHdr.Qty * (Convert(smallmoney,100-cust.ShortageAllowed)/100)) " & _
                "               <= ISNULL((Select Sum(invItem.ShippedQty) From InvoicePODtl invItem " & _
                "                           Inner Join InvoiceHdr invHdr on invHdr.pRowID = invItem.InvHdrID " & _
                "                           Inner Join VesselAWBDtl invAWB on invAWB.pRowID = invHdr.AWBNo " & _
                "                           Inner Join VesselHeader vslHdr on vslHdr.pRowID = invAWB.VesselHdrID And vslHdr.ActETD is not null " & _
                "                           Where invItem.PoItemHdrID = PoItemHdr.pRowID),0) "
            'strQry = "Update POItemHdr Set Status = 65 " & _
            '    " From POItemHdr " & _
            '    " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID And Convert(int,POHdr.Status) < 50 " & _
            '    " Where POItemHdr.Status < 50 " & _
            '    "       And POItemHdr.pRowID in (Select iItem.POItemHdrID " & _
            '    "           From VesselAWBDtl AWB " & _
            '    "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
            '    "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
            '    "           Where AWB.VesselHdrID = '" & strpRowID & "') " & _
            '    "       And POItemHdr.Qty - ISNULL((Select Sum(invItem.ShippedQty) From InvoicePODtl invItem " & _
            '    "           Inner Join InvoiceHdr invHdr on invHdr.pRowID = invItem.InvHdrID " & _
            '    "           Inner Join VesselAWBDtl invAWB on invAWB.pRowID = invHdr.AWBNo " & _
            '    "           Inner Join VesselHeader vslHdr on vslHdr.pRowID = invAWB.VesselHdrID And vslHdr.ActETD is not null " & _
            '    "           Where invItem.PoItemHdrID = PoItemHdr.pRowID),0) <= 0 "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            strQry = "Update POHdr set Status = '65' " & _
                " From POHdr  " & _
                " Where Convert(Int, POHdr.Status) < 50 " & _
                "       And POHdr.pRowID in (Select POItemHdr.POID " & _
                "           From VesselAWBDtl AWB " & _
                "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                "           Inner join POItemHdr On POItemHdr.pRowID = iItem.POItemHdrID " & _
                "           Where POItemHdr.POID = POHdr.pRowID And AWB.VesselHdrID = '" & strpRowID & "') " & _
                "       And ISNULL((Select Count(*) From POItemHdr POItem " & _
                "           Where POItem.POID = POHdr.pRowID And POItem.Status < 50),0) <= 0 "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Return True
        End Function
        Private Function UpdatePOModLogV1() As Boolean
            Dim strQry As String
            Dim intLoop As Integer

            '------------------------------Update Satus In PO Mod Log-------------------------------------'
            strQry = "Select POItemHdr.pRowID " & _
                  " From POItemHdr " & _
                  " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID And Convert(int,POHdr.Status) < 50 " & _
                  " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                  " Where POItemHdr.Status < 50 " & _
                  "       And POItemHdr.pRowID in (Select iItem.POItemHdrID " & _
                  "           From VesselAWBDtl AWB " & _
                  "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                  "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                  "           Where AWB.VesselHdrID = '" & strpRowID & "') " & _
                  "       And (POItemHdr.Qty * (Convert(smallmoney,100-cust.ShortageAllowed)/100)) " & _
                  "               <= ISNULL((Select Sum(invItem.ShippedQty) From InvoicePODtl invItem " & _
                  "                           Inner Join InvoiceHdr invHdr on invHdr.pRowID = invItem.InvHdrID " & _
                  "                           Inner Join VesselAWBDtl invAWB on invAWB.pRowID = invHdr.AWBNo " & _
                  "                           Inner Join VesselHeader vslHdr on vslHdr.pRowID = invAWB.VesselHdrID And vslHdr.ActETD is not null " & _
                  "                           Where invItem.PoItemHdrID = PoItemHdr.pRowID),0) "
            strQry &= "         " & Chr(253) & "            " & _
                " Select POHdr.pRowID  " & _
                " From POHdr  " & _
                " Where Convert(Int, POHdr.Status) < 50 " & _
                "       And POHdr.pRowID in (Select POItemHdr.POID " & _
                "           From VesselAWBDtl AWB " & _
                "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                "           Inner join POItemHdr On POItemHdr.pRowID = iItem.POItemHdrID " & _
                "           Where POItemHdr.POID = POHdr.pRowID And AWB.VesselHdrID = '" & strpRowID & "') " & _
                "       And ISNULL((Select Count(*) From POItemHdr POItem " & _
                "           Where POItem.POID = POHdr.pRowID And POItem.Status < 50),0) <= 0 "
            Dataset = CommonFxn.GetData(strQry)

            '--------Set PO Status------------------------------'
            UpdatePOStatusV1()

            '--------End Set POStatus--------------------------------'

            If Not IsNothing(Dataset.Tables(0)) And Dataset.Tables(0).Rows.Count <> 0 Then
                For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                    If (POFxn.InsertModLog("048", Dataset.Tables(0).Rows(intLoop).Item("pRowID"), "POItemHdr", "PO Item Status changed to Closed")) < 0 Then Return False
                Next
            End If

            If Not IsNothing(Dataset.Tables(1)) And Dataset.Tables(1).Rows.Count <> 0 Then
                For intLoop = 0 To Dataset.Tables(1).Rows.Count - 1
                    If (POFxn.InsertModLog("028", Dataset.Tables(1).Rows(intLoop).Item("pRowID"), "POHdr", "PO Status changed to Closed")) < 0 Then Return False
                Next
            End If

            '---------------------------------End Update Status IN PO Mod Log------------------------------------'
            Return True
        End Function
#End Region

#End Region

#Region " Delete Vessel "
        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            If Not POFxn.RemoveVessel(strpRowID, IIf(intEntryMode = 1, False, True)) Then
                ErrorCode2Msg("Could not delete " & IIf(intEntryMode = 1, "Final Consolidation for the ", "") & "Vessel")
                btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the " & IIf(intEntryMode = 1, "final Consolidation for the ", "") & "Vessel?')")
                intSaveSuccess = 0
                Exit Sub
            End If
            ErrorCode2Msg()
            intSaveSuccess = 7
        End Sub
#End Region
#Region "Client Side Code"

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder


            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.VesselEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VESSELENTRY', VesselEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)

            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
