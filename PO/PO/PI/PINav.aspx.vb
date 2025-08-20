Namespace BuyerEaseBH

    Partial Class PINav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As DataSet
        Public dtDtl, dtFormConfig As DataTable
        Public sValue, strOptionID, strVal, strPOTypes, strCaptionConfigPrefix, strCaptionTempPONo, strCaptionBuyerPO, strParamString, strParamText, arrParamString(), strRemoveStatus As String
        Public iLoop, intDtFormat, intPOMode, intOpenMode, intPageSize, intSelectedPage, intTotalPages As Integer
        Public IsPOApprovalEnabled, blnAdd, blnEdit, blnView, blnDelete As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(PINav))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionId"))
            strPOTypes = Trim(Request("POTypes"))
            intPOMode = Val(Request("POMode"))
            strParamString = Trim(Request("ParamInfo"))
            intOpenMode = Request("OpenMode")

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If


            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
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
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For iLoop = 81 To 119
                If Trim(arrParamString(iLoop)) <> "" And InStr(Trim(arrParamString(iLoop)), "'") < 1 Then
                    arrParamString(iLoop) = "'" & Replace(arrParamString(iLoop), ",", "','") & "'"
                End If
            Next
            ' --------------------------------------------------------------

            If Not Page.IsPostBack Then intSelectedPage = 0
            dtDtl = FillData()

            ' -- User Rights ------------------------------------------------------------
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") AndAlso (Not IsNothing(dtDtl) AndAlso dtDtl.Rows.Count > 0)

            btnBulkUpdate.Visible = (intPOMode < 10)
            '----------------------------------------------------------------------------

            Me.Title = "Performa Invoice"
            ErrorCode2Msg()
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub Buttgo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles Buttgo.ServerClick   '', cboAssoType.SelectedIndexChanged
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue, strValue1, strJoin As String

            ' ---------------------------------------------------------------------------
            strSql = "SELECT ROW_NUMBER() OVER(ORDER BY POHdr.PIHdrID DESC) AS RowNumber, " & _
                " DENSE_RANK() OVER (ORDER BY POHdr.PIHdrID DESC) AS RowFilter, " & _
                " POHdr.pRowID, CONVERT(INT, POHdr.POType) As POTypeID, POHdr.IIPONo, POHdr.ReciptDate, POHdr.Status, " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.VendorIssueDt, ISNULL(POHdr.FileNumber,'') As FileNumber, " & _
                " ISNULL(POHdr.PaymentID, '') as PaymentID,  ISNULL(GenPay.MainDescr,'') as PaymentTerm,   " & _
                " " & _
                " POHdr.POVerifiedON, POHdr.PIReceivedON, POHdr.PIHdrID AS PIHdrID, ISNULL(POHdr.PINO,'') AS PINO, POHdr.PIDate, POHdr.PIModifiedON, POHdr.PISentON, " & _
                " ISNULL(POHdr.LCNotRequired,0) As LCNotRequired, POHdr.LCExpectedON, POHdr.LCReceivedON,  ISNULL(POHdr.LCNo,'') AS LCNo, POHdr.LCDate, POHdr.LCExpiryON, " & _
                " ISNULL(AssoCustomer.pRowID,'') as CustomerBankID, ISNULL(AssoCustomer.Name,'') as CustomerBank, " & _
                " ISNULL(AssoVendor.pRowID, '') as VendorBankID, ISNULL(AssoVendor.Name, '') as VendorBank, " & _
                " " & _
                " POHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                " ISNULL(POHdr.DeptID,'') As CustomerDepartmentID, ISNULL(GenDept.MainDescr,'') as CustomerDepartment, " & _
                " POHdr.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(POHdr.MerchID,'') As MerchendiserID, ISNULL(Mer.DisplayName,'') as Merchendiser, " & _
                " ISNULL(POHdr.TeamID, '') as TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, ISNULL(teamCo.UserName,'') as Coordinator, " & _
                " ISNULL(POHdr.MRTeam, '') as MRTeam, ISNULL(umMR.UserName,'') as MR,  " & _
                " ISNULL(GenPOLvl.MainDescr,'') as POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr," & _
                " POHdr.OrderType, ISNULL(GenC.MainDescr,'') as CurrencyDescr, ISNULL(GenSea.MainDescr, '') as SeasonDescr, " & _
                " " & _
                " POHdr.ColorID, DeliveryDt = (SELECT MAX(DeliveryDt) FROM POItemHdr WHERE POID = POHdr.pRowID), " & _
                " ISNULL(um.UserName,'') As recUserName, 0 as recDirty " & _
                " FROM POHdr " & _
                " INNER JOIN AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " INNER JOIN GetSubTeamHdrUser('01') umMR on umMR.pRowID = POHdr.MRTeam " & _
                " LEFT JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " LEFT JOIN UserMaster teamCO On teamCO.pUserID = team.CoUserID " & _
                " LEFT JOIN GetSubTeamHdrUser('03') umQR on umQR.pRowID = POHdr.QRID " & _
                " LEFT JOIN GetSubTeamHdrUser('02') umLR on umLR.pRowID = POHdr.LRID " & _
                " LEFT JOIN GetSubTeamHdrUser('04') umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " LEFT JOIN AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " LEFT JOIN AssoDepartment aDept On aDept.pRowID = POHdr.DeptID " & _
                " LEFT JOIN GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
                " LEFT JOIN AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                " LEFT JOIN GenMst GenPOLvl On GenPOLvl.pGenRowID = POHdr.POLevelID " & _
                " LEFT JOIN GenMst GenPrjName On GenPrjName.pGenRowID = POHdr.ProjectName " & _
                " LEFT JOIN GenMst GenPOCatg On GenPOCatg.pGenRowID = POHdr.POCatgID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' AND gdCancelReason.pGenRowID = POHdr.POCancelReasonID " & _
                " Left Join AssoAddress AssoVendor on AssoVendor.AddrType = 35 AND AssoVendor.pRowID = POHdr.VendorBankID " & _
                " Left Join AssoAddress AssoCustomer on AssoCustomer.AddrType = 35 AND AssoCustomer.pRowID = POHdr.CustomerBankID " & _
                " Where 1=1 AND ISNULL(PIHdrID,'') <> '' "

            If strList <> "" Then strSql &= " And " & strList

            ' -- Quick Search ----------------------------------------
            If Trim(TxtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                strValue = IIf(Trim(TxtSearch.Value) <> "", Trim(TxtSearch.Value), Trim(arrParamString(46)))
                strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or POHdr.PIHdrID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.PIHdrID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or POHdr.FileNumber like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(POHdr.PINo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or (POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                    "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    "           Where POItemHdr.POID = POHdr.pRowID " & _
                    "               And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.IntroCode like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.IntroCode2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemBriefDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   ) " & _
                    "       ) " & _
                    "   ) " & _
                    ") "
            End If
            ' --------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- PO Types --------------------------------------------
            If Val(arrParamString(22)) > 0 Then
                If Val(arrParamString(22)) < 20 Then
                    strSql &= " And Convert(int, POHdr.POType) < 20 "
                Else
                    strSql &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
                End If
            End If

            'strSql &= " And Convert(int, POHdr.POType) < 50 "
            'If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            '    strSql &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
            'End If
            ' -- End - PO Types --------------------------------------

            ' -- Company ---------------------------------------------
            If Trim(arrParamString(23)) <> "" Then strSql &= " And POHdr.CompanyID = '" & Trim(arrParamString(23)) & "' "
            ' -- End - Company ---------------------------------------

            ' -- Period ----------------------------------------------
            If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
                Select Case Val(arrParamString(24))
                    Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(Val(arrParamString(24)) = 99, "PIDate", IIf(Val(arrParamString(24)) = 98, "PIModifiedON", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "PIReceivedON")))
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                    Case 82                     ' 82 - PI Sent ON
                        strSql &= " And POHdr.PISentON >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, POHdr.PISentON) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                    Case 89                     ' 89 - PO Verified On
                        strSql &= " And POHdr.POVerifiedON >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, POHdr.POVerifiedON) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                    Case 11, 12, 13, 14, 15, 17, 18, 19         ' 11 - Delivery Date; 12 - Confirmed for; 13 - Ex-Factory; 14 - Ext. Delivery Date; 15 - Latest Delivery Date; 17-ETD; 18-Shipment Target; 19-Ship Date
                        strValue = IIf(Val(arrParamString(24)) = 19, "POItemHdr.ShipDt", IIf(Val(arrParamString(24)) = 18, "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)", IIf(Val(arrParamString(24)) = 17, "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))", IIf(Val(arrParamString(24)) = 15, "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))", IIf(Val(arrParamString(24)) = 14, "POItemHdr.ExtendedDt", IIf(Val(arrParamString(24)) = 13, "POItemHdr.ExFactory", IIf(Val(arrParamString(24)) = 12, "POItemHdr.ConfirmDelDt", "POItemHdr.DeliveryDt")))))))
                        strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            " Where POItemHdr.POID = POHdr.pRowID "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                        strSql &= "   ) "

                    Case 16                     ' 16 - Shipment Planned for
                        strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "   Inner Join VesselPOItemDtl vslItm on vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                            "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                            "   Where POItemHdr.POID = POHdr.pRowID "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                        strSql &= "   ) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strSql &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(26))
                Case 1                 ' 0 - Open or 20 - On Hold
                    strSql &= " And (Convert(int,POHdr.Status) in (0,20,70) ) "

                Case 2                  ' 2 - Hold
                    strSql &= " And (Convert(int,POHdr.Status) = 20) "

                Case 3                  ' 3 - Approved
                    If IsPOApprovalEnabled Then strSql &= " And (Convert(int,POHdr.Status) = 70) "

                Case 4                  ' 4 - Pending to Approve
                    If IsPOApprovalEnabled Then strSql &= " And (Convert(int,POHdr.Status) = 0) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- Order Action ----------------------------------------
            Select Case Val(arrParamString(27))
                Case 81, 82                 ' 81 - PI Not Sent; 82 - PI Sent
                    strSql &= " And POHdr.PISentOn is " & IIf(Val(arrParamString(23)) = 82, "not", "") & " Null "
                Case 85                     ' 85 - PI Sent, but LC not Received
                    strSql &= " And POHdr.PISentOn is not null AND POHdr.LCReceivedOn is Null "

                Case 44                  ' 44 - POs not Confirmed
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        " Where POItemHdr.POID = POHdr.pRowID And POItemHdr.ConfirmDelDt is Null ) "

                Case 60                                ' 60 - PO Ready for Invoicing ----------------------------    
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
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "               Where POItemHdr.POID = POHdr.pRowID " & _
                        "                   And POItemHdr.pRowID " & IIf(Val(arrParamString(27)) = 61, "not", "") & " in " & _
                        "                       ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                        "                               Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status <> '50' " & _
                        "                               Where inv.POItemHdrID = POItemHdr.pRowID " & strValue & " ) " & _
                        "           ) "

                Case 71, 79             ' 71 - Invoice Loaded, but not Shipped; 79 - Invoice Shipped
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "               Where POItemHdr.POID = POHdr.pRowID " & _
                        "                   And POItemHdr.pRowID in " & _
                        "                       ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                        "                               Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status = '20' " & _
                        "                               Inner Join VesselAWBDtl awb on awb.pRowID = invH.AWBNo " & _
                        "                               Inner Join VesselHeader vsl on vsl.pRowID = awb.VesselHdrID " & _
                        "                               Where inv.POItemHdrID = POItemHdr.pRowID " & _
                        "                                   And vsl.ActETD is " & IIf(Val(arrParamString(27)) = 79, "not", "") & " null  ) " & _
                        "           ) "

                Case 78        ' 78 - Intial Consolidation not done
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And POItemHdr.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "                   Where vslItm.POItemHdrRowID = POItemHdr.pRowID) " & _
                        "   ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- Color Code ------------------------------------------
            If Val(arrParamString(28)) > 0 Then
                strSql &= " And POHdr.ColorID = " & (Val(arrParamString(28)) - 1) & " "
            End If
            ' -- End - Color Code ------------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(29)) <> "" Then
                strSql &= " And POHdr.POLevelID = '" & Trim(arrParamString(29)) & "' "
            End If
            ' -- End - PO Level --------------------------------------

            ' -- Item - New / Repeat ---------------------------------
            If Val(arrParamString(31)) > 0 Then
                strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                    "   Where POItemHdr.POID = POHdr.pRowID " & _
                    "       And (Case When POItemHdr.ItemRepeat is not null Then POItemHdr.ItemRepeat Else dbo.IsSKURepeat(POItemHdr.pRowID) End) " & IIf(Val(arrParamString(31)) = 1, " < 1", " > 0") & " ) "
            End If
            ' -- End - Item - New / Repeat ---------------------------

            ' -- Item Visibility -------------------------------------
            If Val(arrParamString(33)) > 0 Then
                strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                    "   Where POItemHdr.POID = POHdr.pRowID " & _
                    "       And POItemHdr.HotStatus = " & (Val(arrParamString(33)) - 1) & " ) "
            End If
            ' -- End - Item Visibility -------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strSql &= " And (" & _
                            "  POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.FileNumber like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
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
                        strSql &= " And (POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                            "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                            "           Where POItemHdr.POID = POHdr.pRowID " & _
                            "               And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdHdrClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "       ) " & _
                            "   ) "

                    Case 30
                        strSql &= " And (" & _
                            " POHdr.PIHdrID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.PIHdrID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or ISNULL(POHdr.PINo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                    Case Else           ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- PI Search -------------------------------------------
            If Trim(arrParamString(47)) <> "" Then
                strValue = Trim(arrParamString(47))
                strSql &= " And (" & _
                    " POHdr.PIHdrID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.PIHdrID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ISNULL(POHdr.PINo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
                'strSql &= " And (POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '    " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                '    " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '    " Or POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                '    " Or POHdr.FileNumber like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                '    " ) "
            End If
            ' -- End - PO Search -------------------------------------

            ' -- Item Search -----------------------------------------
            If Trim(arrParamString(48)) <> "" Then
                strValue = Trim(arrParamString(48))
                strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                    "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                    "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                    "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                    "           Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                    "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                    "           Where POItemHdr.POID = POHdr.pRowID " & _
                    "               And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    "                   ) " & _
                    "       ) "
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
            strSql &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(89)), "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where POItemHdr.POID = POHdr.pRowID ##WHERE## )")

            ' Product Sub Category
            strSql &= FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", Trim(arrParamString(90)), "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Where POItemHdr.POID = POHdr.pRowID ##WHERE## )")

            ' Product
            strSql &= FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(91)), "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where POItemHdr.POID = POHdr.pRowID ##WHERE## )")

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
            strSql &= FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(102)), "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join MaterialMst mm On mm.pRowID = itm.BaseMatID " & _
                " Where POItemHdr.POID = POHdr.pRowID ##WHERE## )")

            ' Base Material; Production Route; Composition; Quota Category & Size Group
            strJoin = "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where POItemHdr.POID = POHdr.pRowID  ##WHERE## )"
            strSql &= FrontObject.GetMultiSelectionHelp("itm.BaseMatID", Trim(arrParamString(103)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("itm.TnAID", Trim(arrParamString(104)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("itm.ComposID", Trim(arrParamString(105)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("itm.QCatgID", Trim(arrParamString(106)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("itm.ThemeID", Trim(arrParamString(113)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("itm.SizeGroupID", Trim(arrParamString(114)), strJoin)

            ' Ship Via; Port of Loading; Port of Discharge
            strJoin = "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr  Where POItemHdr.POID = POHdr.pRowID  ##WHERE## )"
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", Trim(arrParamString(107)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(108)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(109)), strJoin)

            ' Project Name
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(110)))

            ' Activity
            strJoin = " POHdr.pRowID in (SELECT POItemHdr.POID FROM POItemHdr" & _
                    " INNER JOIN POItemDtl ON POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    " INNER JOIN POTnA ON POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                    "   WHERE POItemHdr.POID = POHdr.pRowID ##WHERE##) "
            strSql &= FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111), strJoin)

            ' Team Co-Ordinator
            strSql &= FrontObject.GetMultiSelectionHelp("Team.CoUserID", arrParamString(112))

            ' Responsibility
            strJoin = " POHdr.pRowID in (SELECT POItemHdr.POID FROM POItemHdr" & _
                " INNER JOIN POItemDtl ON POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " INNER JOIN POTnA ON POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                " INNER JOIN SubTeamHeader res ON res.pRowID = POTnA.SubTeamID " & _
                " WHERE POItemHdr.POID = POHdr.pRowID ##WHERE##) "
            strSql &= FrontObject.GetMultiSelectionHelp("res.HeadUserID", Trim(arrParamString(115)), strJoin)

            ' Season + Part
            strJoin = "POHdr.pRowID in (SELECT PO1.pRowID FROM POHdr PO1 " & _
               " INNER JOIN POItemHdr Hdr1 ON Hdr1.POID = PO1.pRowID " & _
               " INNER JOIN POItemDtl Dtl1 ON Dtl1.POItemHdrID = Hdr1.pRowID " & _
               " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
               " WHERE PO1.pRowID = POHdr.pRowID  ##WHERE## )"
            strSql &= FrontObject.GetMultiSelectionHelp("ISNULL(PO1.SeasonID, itm.SeasonID) + ')SI(' + ISNULL(itm.IntroCode2,'')", Trim(arrParamString(116)), strJoin)

            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            strSql = " WITH ROW_TABLE AS (" & strSql & ") " & _
               "   SELECT *, (SELECT MAX(RowFilter) FROM ROW_TABLE) As TotalRecords " & _
               "   FROM ROW_TABLE " & _
               "   WHERE RowFilter > " & (intSelectedPage * intPageSize) & " " & _
               "       AND RowFilter <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
               "   ORDER BY RowFilter  "

            ' strSql = "select tbl.* from (" & strSql & ") tbl Where tbl.TeamMode >=0 "
            ' --------------------------------------------------------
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


            ' --- Compute Total Number of Pages ----------------------
            'Dim intRemainder As Integer
            'intRemainder = 0 : intTotalPages = 1
            'If Dataset.Tables(0).Rows.Count > 0 Then intTotalPages = Val(Dataset.Tables(0).Rows(0)("TotalRecords"))
            'intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            'If intRemainder > 0 Then intTotalPages += 1
            'If Trim(strSearchPageForString) <> "" Then
            '    Dim drSearchPage() As DataRow

            '    drSearchPage = dtItem.Select("BuyerPONo = '" & Trim(Replace(strSearchPageForString, "'", "''")) & "'")

            '    If drSearchPage.Length > 0 Then
            '        intSelectedPage = System.Math.DivRem(drSearchPage(0).Item("RowNumber"), intPageSize, intRemainder)
            '    End If
            'End If
            'intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------



        End Function

        Public Sub FillGrid()

            If IsNothing(dtDtl) OrElse dtDtl.Rows.Count < 1 Then Exit Sub

            Dim j, iCheckbox, iTotalCount, intTnAUpCount, intReviseTnAUpCount, intAddActivityUpCount, intPOTypeID As Integer
            Dim strSelect, strJoin, strAnchorEntry, strValue, strValue2, strCustomerIDs, strVendorIDs As String
            Dim dtItem As DataTable

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ================ Heading ==========================================================================================
            ' ---------------- Row 1 -------------------------------------------------------------------
            iTotalCount = 6
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' rowspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderTopSilver questext2 Bold'>Sr.No.</td>")

            ' PI Details
            Response.Write("<td nowrap width='8%' colspan='8' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>PI Details</td>")

            ' PO Details
            Response.Write("<td  nowrap width='8%' colspan='8' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>PO Details</td>")

            ' Select
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>Select")
            Response.Write("<br /><input type='checkbox' name='chkSelectAll' id='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkRemove','chk',this.checked,'hdCheckBoxCount',true) />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Row 2 -------------------------------------------------------------------
            Response.Write("<tr>")

            ' PI Details
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>PI Number</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>PI Date</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Received ON</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Modified ON</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Sent ON</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Customer</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Vendor</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>")
            Response.Write("Vendor's Bank")
            Response.Write("</td>")

            ' PO Details
            strCaptionBuyerPO = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16"))

            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'></td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>" & strCaptionBuyerPO & "</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>PO Date</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "14")) & "</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>Payment Term</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>Season</td>")

            '' Verified ON
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>Verified ON</td>")

            Response.Write("</tr>")

            ' ------------------------------------------------------------------------------------------
            ' ===================================================================================================================

            '' ======== Put Details ==============================================================================================
            'iCanEdit = 0
            strCustomerIDs = "" : strVendorIDs = "" : iCheckbox = 0
            intTnAUpCount = 0 : intReviseTnAUpCount = 0 : intAddActivityUpCount = 0
            Dim dr() As DataRow
            Dim strPONo As String

            dtItem = dtDtl.DefaultView.ToTable(True, "PIHdrID")

            For j = 0 To dtItem.Rows.Count - 1

                strSelect = "" : strJoin = ""

                dr = dtDtl.Select("PIHdrID = '" & dtItem.Rows(j).Item("PIHdrID") & "'")

                ' ---------------- Row N -------------------------------------------------------------------
                Response.Write("<tr>")

                Response.Write("<td nowrap width='1%' rowspan='" & dr.Length & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>" & (j + 1) & "." & "</td>")
                strAnchorEntry = "javascript:jsCallMasterForm(" & Chr(34) & "PIENTRY" & Chr(34) & ", " & Chr(34) & Trim(dr(0).Item("PIHdrID")) & Chr(34) & "," & _
                                 "" & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"
                ' PI Received ON
                Response.Write("<td nowrap width='1%' rowspan='" & dr.Length & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dr(0).Item("PINo")) & "</a>")
                Response.Write("</td >")

                Response.Write("<td nowrap width='1%' rowspan='" & dr.Length & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & CommonFxn.DateCheck.DateToString(dr(0).Item("PIDate")) & "</a>")
                Response.Write("</td >")

                Response.Write("<td nowrap width='1%' rowspan='" & dr.Length & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & CommonFxn.DateCheck.DateToString(dr(0).Item("PIReceivedON")) & "</a>")
                Response.Write("</td >")

                Response.Write("<td nowrap width='1%' rowspan='" & dr.Length & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & CommonFxn.DateCheck.DateToString(dr(0).Item("PIModifiedON")) & "</a>")
                Response.Write("</td >")

                Response.Write("<td nowrap width='1%' rowspan='" & dr.Length & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & CommonFxn.DateCheck.DateToString(dr(0).Item("PISentON")) & "</a>")
                Response.Write("</td >")

                Response.Write("<td width='1%' align='left' rowspan='" & dr.Length & "' valign='top' class='BorderRight BorderTopSilver questext2'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dr(0).Item("Customer")) & "</a>")
                Response.Write("</td >")

                Response.Write("<td width='1%' align='left' rowspan='" & dr.Length & "' valign='top' class='BorderRight BorderTopSilver questext2'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dr(0).Item("Vendor")) & "</a>")
                Response.Write("</td >")

                Response.Write("<td nowrap width='1%' rowspan='" & dr.Length & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dr(0).Item("VendorBank")) & "</a>")
                Response.Write("</td >")

                For i = 0 To dr.Length - 1

                    ' PO Details
                    If i > 0 Then Response.Write("<tr>")

                    intPOTypeID = Val(Trim(dr(i).Item("POTypeID")))
                    'strAnchorEntry = "javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dr(i).Item("pRowID")) & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")"
                    strAnchorEntry = "javascript:jsCallMasterForm(" & Chr(34) & "PIENTRY" & Chr(34) & ", " & Chr(34) & Trim(dr(0).Item("PIHdrID")) & Chr(34) & "," & _
                                "" & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"

                    ' Icon
                    strValue = FrontObject.PurchaseOrderStatus(Val(dr(i).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                    strValue2 = FrontObject.PurchaseOrderStatus(Val(dr(i).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                    Response.Write("<td width='1%' align='center' valign='top' class='BorderRight BorderTopSilver questext2'>")
                    Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                    Response.Write("</td>")

                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dr(i).Item("BuyerPONo")) & "</a>")
                    Response.Write("</td >")

                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & CommonFxn.DateCheck.DateToString(dr(i).Item("BuyerPODt")) & "</a>")
                    Response.Write("</td >")

                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dr(i).Item("FileNumber")) & "</a>")
                    Response.Write("</td >")

                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dr(i).Item("PaymentTerm")) & "</a>")
                    Response.Write("</td >")

                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & CommonFxn.DateCheck.DateToString(dr(i).Item("DeliveryDt")) & "</a>")
                    Response.Write("</td >")

                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dr(i).Item("SeasonDescr")) & "</a>")
                    Response.Write("</td >")

                    '' Verified ON
                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & CommonFxn.DateCheck.DateToString(dr(i).Item("POVerifiedON")) & "</a>")
                    Response.Write("</td >")

                    ' Remove Checkbox
                    Response.Write("<td width='1%' align='center' valign='top' class='BorderRight BorderTopSilver questext2'>")
                    strValue = Trim(dr(i).Item("pRowID")) & "|" & Trim(dr(i).Item("PIHdrID"))
                    Response.Write("<input type='checkbox' id='chkRemove_" & iCheckbox & "' name='chkRemove_" & iCheckbox & "' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                    Response.Write("</td>")

                    'End If
                    If i = dr.Length - 1 Then Response.Write("</tr>")
                    iCheckbox += 1

                Next
            Next

            '' --------------------------Footer------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='18' align='right' class='BorderTopSilver questext2'>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("</table>")
            '' ------------------------------------------------------------------------------------------

        End Sub
#End Region

#Region " Save Data "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            If Trim(Request("hdBulkActionParameter")) = "" Then Return
            Dim strQry, arrCheck(), arrChk() As String
            Dim i, iError, intError As Integer

            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                strQry = " UPDATE POHdr SET "
                strQry &= " PIReceivedON = NULL, PIDate = NULL, PINO = '', PIModifiedON = NULL, PISentON = NULL, PIHdrID = NULL "
                strQry &= " WHERE pRowID = '" & Trim(arrChk(0)) & "' "
                iError = CommonFxn.ExecuteQuery(strQry)

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") & IIf(iError < 0, 0, 1) & "`" & FrontObject.removeZeros(arrChk(0), 3)
            Next

            If intError > 0 Then ErrorCode2Msg("Could not update the PI for some of the PO(s)")
            dtDtl = FillData()
        End Sub

        Private Sub DeletePI()

        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.PINav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            'Page.ClientScript.RegisterClientScriptInclude("PerformaInvoicePO_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/PerformaInvoice_PO.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('PINAV', PINav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object ----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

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
            sbScript.Append("       alert('Please select at least ONE PO of PI.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to remove selected PO(s) from PI(s) ?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Add PO ----------------------------------------------------------
            sbScript.Append("function AddPI() {" & vbNewLine)
            sbScript.Append("   javascript:jsOpenHelp('991', 'hdPerformaInvoice_PO_AddRowDs', 'hdPerformaInvoice_PO_AddRowID', 'btnPerformaInvoice_PO_AddRow', '', -1, 1);")

            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function PerformaInvoice_PO_HelpSelected() {" & vbNewLine)
            sbScript.Append("   var i, arr, sReturnIDs, sPONo, dPODt = '';" & vbNewLine)
            sbScript.Append("   sPONo = GetValueByID('hdPerformaInvoice_PO_AddRowDs');" & vbNewLine)
            sbScript.Append("   sPORowID = GetValueByID('hdPerformaInvoice_PO_AddRowID');" & vbNewLine)
            sbScript.Append("   if (IsBlank(sPORowID)) return;" & vbNewLine)
            sbScript.Append("   SetValueByID('hdPerformaInvoice_PO_AddRowID', '', ''); SetValueByID('hdPerformaInvoice_PO_AddRowDs', '', '');" & vbNewLine)
            sbScript.Append("   javascript:jsCallMasterForm(" & Chr(34) & "PIENTRY" & Chr(34) & ", " & Chr(34) & Chr(34) & "," & _
                                 "" & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ",sPORowID)" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub
#End Region

    End Class
End Namespace
