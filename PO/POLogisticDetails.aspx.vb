Imports System.Collections.Generic

Namespace BuyerEaseBH

    Partial Class POLogisticDetails
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As DataSet
        Public dtDtl, dtFormConfig As DataTable
        Public strOptionID, scScript, strVal, strPOTypes, strPOTypesDescr, strCaptionConfigPrefix, strCaptionTempPONo, strCaptionBuyerPO, strParamString, strParamText, arrParamString(), strRemoveStatus As String
        Public iLoop, intDtFormat, intPOMode, intOpenMode, intPageSize, intSelectedPage, intTotalPages As Integer
        Public IsPOApprovalEnabled, blnEdit, blnCanPlanTnA, blnCanPlanOnHoliday, blnExtend, blnExtendMulti, blnCommission, blnShowCustomer, blnShowVendor, blnChangeCommType As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(POLogisticDetails))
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

            scScript = ""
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
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnExtendMulti = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "032")
            If blnExtendMulti Then blnExtend = blnExtendMulti
            If Not blnExtend Then blnExtend = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")
            blnCommission = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "036")
            blnCanPlanTnA = CommonFxn.GetOption("301016011")
            blnChangeCommType = CommonFxn.GetOption("301015043")    'can change commission type [%,Amt]
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0
            btnBulkUpdate.Visible = (intPOMode < 10)
            '----------------------------------------------------------------------------

            strPOTypesDescr = POFxn.GetPOTypeDescr(strPOTypes) & IIf(intPOMode < 1, " - Logistic Details", IIf(intPOMode < 10, " - Bulk Process", " - Planning"))
            Me.Title = strPOTypesDescr
            ErrorCode2Msg()
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("POBULKFORMATE_" & Format(intPOMode, "00"))
            BuildClientSideScript()
        End Sub
        Private Sub Buttgo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles Buttgo.ServerClick   '', cboAssoType.SelectedIndexChanged
            intSelectedPage = 0
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue, strValue1, strCommentView, strJoin As String

            ' ---------------------------------------------------------------------------
            strSql = "SELECT ROW_NUMBER() OVER(ORDER BY POHdr.pRowID DESC) AS RowNumber, " & _
                " POHdr.pRowID, CONVERT(INT, POHdr.POType) As POTypeID, POHdr.IIPONo, POHdr.ReciptDate, POHdr.Status, " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.VendorIssueDt, POHdr.POVerifiedON, " & _
                " " & _
                " ISNULL(POHdr.PIHdrID,'') AS PIHdrID, ISNULL(POHdr.PINO,'') AS PINO, POHdr.PIDate, POHdr.PIReceivedON, POHdr.PIModifiedON, POHdr.PISentON, " & _
                " " & _
                " ISNULL(POHdr.LCNotRequired,0) As LCNotRequired, POHdr.LCExpectedON, POHdr.LCReceivedON,  ISNULL(POHdr.LCNo,'') AS LCNo, POHdr.LCDate, POHdr.LCExpiryON, " & _
                " ISNULL(AssoCustomer.pRowID,'') as CustomerBankID, ISNULL(AssoCustomer.Name,'') as CustomerBank, " & _
                " ISNULL(AssoVendor.pRowID, '') as VendorBankID, ISNULL(AssoVendor.Name, '') as VendorBank, " & _
                " " & _
                " ISNULL(POHdr.PriceTermID,'') as PriceTermID, ISNULL(GenP.MainDescr,'') as PriceTerm," & _
                " ISNULL(POHdr.PaymentID,'') as PaymentTermID, ISNULL(GenPay.MainDescr,'') as PaymentTerm," & _
                " ISNULL(POHdr.ShipmentTerms,'') as ShipmentTermID, ISNULL(GenS.MainDescr,'') as ShipmentTerm, " & _
                " " & _
                " POHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                " ISNULL(POHdr.DeptID,'') As CustomerDepartmentID, ISNULL(GenDept.MainDescr,'') as CustomerDepartment, " & _
                " POHdr.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(POHdr.MerchID,'') As MerchendiserID, ISNULL(Mer.DisplayName,'') as Merchendiser, " & _
                " ISNULL(POHdr.TeamID, '') as TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, ISNULL(teamCo.UserName,'') as Coordinator, " & _
                " ISNULL(POHdr.MRTeam, '') as MRTeam, ISNULL(umMR.UserName,'') as MR,  " & _
                " ISNULL(POHdr.QRID, '') as QRID, ISNULL(umQR.UserName,'') as QR, " & _
                " ISNULL(POHdr.LRID, '') as LRID, ISNULL(umLR.UserName,'') as LR, " & _
                " ISNULL(POHdr.QPAID, '') as QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
                " ISNULL(GenPOLvl.MainDescr,'') as POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr," & _
                " POHdr.OrderType, ISNULL(GenC.MainDescr,'') as CurrencyDescr, ISNULL(GenSea.MainDescr, '') as SeasonDescr, " & _
                " " & _
                " ISNULL(POHdr.POCancelReasonID, '') as POCancelReasonID, " & _
                " ISNULL(gdCancelReason.MainDescr, POHdr.POCancelReasonDescr) as POCancelReasonDescr, " & _
                " POHdr.ColorID, " & _
                " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode, " & _
                "  " & POFxn.GetUserInPOTeamCount("0,5") & " As IsCoordinator, " & _
                 " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '51' And e1.ContextID = POHdr.pRowID) As EnclCount, " & _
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
                " Where 1=1 "

            If strList <> "" Then strSql &= " And " & strList

            ' -- Associate Login -------------------------------------
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            ' --------------------------------------------------------

            ' -- Quick Search ----------------------------------------
            If Trim(TxtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                strValue = IIf(Trim(TxtSearch.Value) <> "", Trim(TxtSearch.Value), Trim(arrParamString(46)))
                strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or POHdr.FileNumber like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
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
            If Val(strPOTypes) = 900012 Then
                strSql &= " And Convert(int, POHdr.POType) > 50 "
                If Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then
                    strSql &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("POTypes")) & ") "
                End If
            Else
                strSql &= " And Convert(int, POHdr.POType) < 50 "
                If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
                    strSql &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
                End If
            End If
            ' -- End - PO Types --------------------------------------

            ' -- Company ---------------------------------------------
            If Trim(arrParamString(23)) <> "" Then strSql &= " And POHdr.CompanyID = '" & Trim(arrParamString(23)) & "' "
            ' -- End - Company ---------------------------------------

            ' -- Period ----------------------------------------------
            If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
                Select Case Val(arrParamString(24))
                    Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                    Case 82, 87                 ' 82 - PI Sent ON; 87 - LC Receipt ON
                        strValue = IIf(Val(arrParamString(24)) = 87, "LCReceivedON", "PISentON")
                        strSql &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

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

                    Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                        strValue = IIf(Val(arrParamString(24)) = 26, "StartDt", IIf(Val(arrParamString(24)) = 27, "EndDt", "TnAAddDt"))
                        strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "   Where POItemHdr.POID = POHdr.pRowID "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And POItemDtl." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, POItemDtl." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                        strSql &= "   ) "

                    Case 30, 31, 32, 33, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                        strValue = "" : strValue1 = ""
                        If Val(arrParamString(24)) < 50 Then
                            strValue = "EstimatedDt"
                            strValue1 &= " And POTnA.ActualDt is null "
                        Else
                            strValue = "ActualDt"
                        End If

                        If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000001' "
                        ElseIf InStr("--32--52--", Val(arrParamString(24))) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000002' "
                        ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000003' "
                        End If

                        strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                            "   Where POItemHdr.POID = POHdr.pRowID "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And POTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, POTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                        strSql &= "       " & strValue1 & " ) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strSql &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- Order Status ----------------------------------------
            strValue = ""
            Select Case Val(arrParamString(26))
                Case 0                  ' 0 - Open or On Hold
                    strValue &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POIH.Status) in (0,20)  "
                Case 11                  ' 11 - Open Only
                    strValue &= " And Convert(int,POHdr.Status) in (0,70) And Convert(int,POIH.Status) in (0)  "
                Case 20                 ' 20 - Hold
                    strValue &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POIH.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) = 20) ) "
                Case 10                 ' 10 - Pending to Approve
                    If IsPOApprovalEnabled Then strValue &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POIH.Status,0) in (0,20) ) "
                Case 70                 ' 70 - Approved
                    If IsPOApprovalEnabled Then strValue &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POIH.Status,0) in (0,20) ) "

                Case 50                  ' 50 - Cancelled
                    strValue &= " And ((POHdr.Status = '50' And ISNULL(POIH.Status,0) <> 65) Or ISNULL(POIH.Status,0) = 50) "
                Case 65                  ' 65 - Closed
                    strValue &= " And ( (POHdr.Status = '65' And ISNULL(POIH.Status,0) <> 50) Or ISNULL(POIH.Status,0) = 65) "

                Case 95                  ' 95 - Open POos
                    strValue &= " And Convert(int,POHdr.Status) in (0) "
                Case 96                  ' 96 - Not Cancelled
                    strValue &= " And Convert(int,POHdr.Status) not in (50) AND ISNULL(POIH.Status,0) not in (50) "
                Case 97                  ' 97 - Balance to Ship
                    strValue &= " And Convert(int,POHdr.Status) in (0,20,70) AND ISNULL(POIH.Status,0) in (0,20) AND ISNULL(POIH.Qty,0) > ISNULL(POIH.ShippedQty,0) "
                Case 98                  ' 98 - Business (Open, Shipped, Hold), i.e., Shipped + Balance to Ship > 0
                    strValue &= " And ( ISNULL(POIH.ShippedQty,0) > 0 " & _
                        "                   Or ( " & _
                        "                           Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20) " & _
                        "                               And ISNULL(POIH.Qty,0) >= ISNULL(POIH.ShippedQty,0) " & _
                        "                       ) " & _
                        "           ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            If Trim(strValue) <> "" Then
                strSql &= " And POHdr.pRowID in (Select POIH.POID From POItemHdr POIH " & _
                    "                       Where POIH.POID = POHdr.pRowID " & Trim(strValue) & " ) "
            End If
            ' -- End - Order Status ----------------------------------

            ' -- Order Action ----------------------------------------
            Select Case Val(arrParamString(27))
                Case 81, 82                 ' 81 - PI Not Sent; 82 - PI Sent
                    strSql &= " And POHdr.PISentOn is " & IIf(Val(arrParamString(23)) = 82, "not", "") & " Null "
                Case 86, 87                 ' 86 - LC not Received; 87 - LC Received
                    strSql &= " And POHdr.LCReceivedOn is " & IIf(Val(arrParamString(23)) = 87, "not", "") & " Null "
                Case 85                     ' 85 - PI Sent, but LC not Received
                    strSql &= " And POHdr.PISentOn is not null AND POHdr.LCReceivedOn is Null "

                Case 80        ' 80 - Less Shipment Days Allowed
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   INNER JOIN ItemMst I2 on I2.pRowID = POItemDtl.ItemID " & _
                        "   INNER join GenMst GenProd On GenProd.pGenRowID = I2.ProdID " & _
                        "   INNER Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(I2.TnAID,ISNULL(Cust.WorkFlowID,GenProd.ChrVal2)) " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "      AND ISNULL(DateDiff(d, POItemDtl.StartDt, POItemDtl.EndDt),0) > 0 AND ISNULL(DateDiff(d, POItemDtl.StartDt, POItemDtl.EndDt),0) < ISNULL(TnAMst.CalenderDays,0) " & _
                        "   ) "

                Case 44                  ' 44 - POs not Confirmed
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        " Where POItemHdr.POID = POHdr.pRowID And POItemHdr.ConfirmDelDt is Null ) "

                Case 41, 42              ' 41 - T & A not made; 42 - Me as Owner
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
                        "   ) "
                    If Val(arrParamString(27)) = 42 Then strSql &= " And " & POFxn.GetUserInPOTeamCount(Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " > 0 "

                Case 36, 37              ' 36 - T&A is planned beyond End Date; 37 - T&A is planned beyond Latest Delivery Date
                    strValue = IIf(Val(arrParamString(23)) = 37, "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)", "POItemDtl.EndDt")
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POTnA " & _
                        "   INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                        "   INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "      AND POTnA.PlanDt is not null AND DATEDIFF(dd, " & strValue & ", POTnA.PlanDt) > 0 " & _
                        "   ) "

                Case 46, 47              ' 46 - POs having Material missing; 47 -POs having Less Material defined
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   Inner Join ItemMst I1 on I1.PRowID = POItemDtl.ItemID " & _
                        "   Inner Join GenMst GenProd on GenProd.pGenRowID = I1.ProdID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And (Select Count(*) From ItemCostsheet itmBOM Where itmBOM.ItemID = I1.pRowID And itmBOM.ComponentType = 1) " & _
                        "            < " & IIf(Val(arrParamString(23)) = 47, "ISNULL(GenProd.numVal5,0)", "1") & " " & _
                        "   ) "

                Case 88                         ' 88 - PO Received after Work has started for the Item
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemDtl " & _
                        "   Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        "   Where POItemDtl.ItemID IN ( " & _
                        "           			Select POItemDtlOther.ItemID " & _
                        "           			From POTnA POTnAOther " & _
                        "           			Inner Join POItemDtl POItemDtlOther on POItemDtlOther.pRowID = POTnAOther.POItemDtlRowID " & _
                        "           			Inner Join POItemHdr POItemHdrOther on POItemHdrOther.pRowID = POItemDtlOther.POItemHdrID " & _
                        "           			Inner Join POHdr POHdrOther on POHdrOther.pRowID = POItemHdrOther.POID " & _
                        "                               Where ISNULL(POTnAOther.ActualDt, POTnAOther.StartActualDt) Is Not null " & _
                        "           				AND DATEDIFF(dd, ISNULL(POTnAOther.ActualDt,POTnAOther.StartActualDt), POHdr.recAddDt) > 0 " & _
                        "           				And POItemDtlOther.ItemID = POItemDtl.ItemID " & _
                        "           				And ISNULL(POHdrOther.CustomerID,'') = ISNULL(POHdr.CustomerID,'') " & _
                        "           				And ISNULL(POHdrOther.VendorID,'') = ISNULL(POHdr.VendorID,'') " & _
                        "           				And ISNULL(POHdrOther.SeasonID,'') = ISNULL(POHdr.SeasonID,'') " & _
                        "           				AND POHdrOther.pRowID <> POHdr.pRowID " & _
                        "           ) " & _
                        "   ) "
                Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                    strCommentView = " Select cp1.pRowID, cp1.ContextType, cp1.ContextID " & _
                        " From Comment cp1 " & _
                        " Where cp1.ContextType = '51' " & _
                        " UNION " & _
                        " Select cp2.pRowID, cp2.ContextType, POItemHdr.POID as ContextID " & _
                        " From Comment cp2 " & _
                        " Inner Join POItemHdr on POItemHdr.pRowID = cp2.ContextID " & _
                        " Where cp2.ContextType = '52' " & _
                        " UNION " & _
                        " Select cp3.pRowID, cp3.ContextType, POItemHdr.POID as ContextID " & _
                        " From Comment cp3 " & _
                        " Inner Join POTnA on POTnA.pRowID = cp3.ContextID " & _
                        " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                        " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        " Where cp3.ContextType = '41' "

                    strSql &= " And (Select Count(*) from (" & strCommentView & ") c1 " & _
                        "               Where c1.ContextID = POHdr.pRowID "
                    If Val(arrParamString(27)) = 31 Then
                        strSql &= " /* Comment Not Read by User */ " & _
                            " And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                            "                           Where cl1.CommentHdrID = c1.pRowID " & _
                            "                               And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                            " /* Comment have No Attention or Me as Attention */ " & _
                            " And ( " & _
                            " 	        ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
                            "       OR " & _
                            " 	        ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & CommonFxn.User.ID & "') ) " & _
                            "      ) "
                    End If
                    strSql &= "           ) > 0 "

                Case 51, 52, 53, 56                     ' 50 - Any Activity; 51 - Inline; 52 - Mid; 53 - Final; 56 - Activity Not done
                    If InStr("--31--51--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                    ElseIf InStr("--32--52--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                    ElseIf InStr("--33--53--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                    Else
                        strValue1 = ""
                    End If

                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And POTnA.ActualDt is null " & _
                        "       " & strValue1 & " " & _
                        "   ) "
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

                Case 81, 82, 83                    ' 81 - Goods not received; 82 - Goods received, but QC pending; 83 - Goods received and QC done
                    'strValue = "" : strValue1 = ""
                    'If Val(arrParamString(27)) = 62 Then            ' 62 - Invoice made, but MR Approval pending
                    '    strValue = " And inv.MRApproval is null "
                    'ElseIf Val(arrParamString(27)) = 63 Then        ' 63 - Invoice not Ready
                    '    strValue = " And invH.Status <> '20' "
                    'ElseIf Val(arrParamString(27)) = 66 Then        ' 66 - Invoice Ready, but not Loaded 
                    '    strValue = " And invH.Status = '20' And invH.AWBNo is null "
                    'End If
                    'strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                    '    "               Where POItemHdr.POID = POHdr.pRowID " & _
                    '    "                   And POItemHdr.pRowID " & IIf(Val(arrParamString(27)) = 61, "not", "") & " in " & _
                    '    "                       ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                    '    "                               Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status <> '50' " & _
                    '    "                               Where inv.POItemHdrID = POItemHdr.pRowID " & strValue & " ) " & _
                    '    "           ) "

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

                    Case 16             ' 16 - Company
                        strSql &= " And (ISNULL(Co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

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
                    Case 22             ' 22 - Voyage
                        strSql &= " And (POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "           Inner Join GenMst GenShipM on GenShipM.pGenRowID = POItemHdr.ShipModeID " & _
                            "           Inner Join GenMst GenPortL on GenPortL.pGenRowID = POItemHdr.PortOfLoadingID " & _
                            "           Inner Join GenMst GenPortD on GenPortD.pGenRowID = POItemHdr.PortOfDischargeID " & _
                            "           Where POItemHdr.POID = POHdr.pRowID " & _
                            "               And ( POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenShipM.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenShipM.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortL.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortL.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortD.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortD.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "       ) " & _
                            "   ) "

                    Case Else           ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- PO Search -------------------------------------------
            If Trim(arrParamString(47)) <> "" Then
                strValue = Trim(arrParamString(47))
                strSql &= " And (POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or POHdr.FileNumber like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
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
            strSql &= FrontObject.GetMultiSelectionHelp("ISNULL(POItemHdr.SizeGroupID, itm.SizeGroupID)", Trim(arrParamString(114)), strJoin)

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
               "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
               "   FROM ROW_TABLE " & _
               "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
               "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
               "   ORDER BY RowNumber  "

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
        End Function

        Public Sub FillGrid()
            Dim j, iCount, iTotalCount, intPOTypeID, intAllCommentCount, intUnreadCommentCount, iCanEdit, intTnAStatus, intPOItemHdrCount, intTnAUpCount, intReviseTnAUpCount, intAddActivityUpCount As Integer

            Dim strQry, strSelect, strJoin, strShowNoShowValue, strAnchorPOEntry, strAnchorPOItem, strValue, strValue1, strValue2, strPORef, strCustomerIDs, strVendorIDs, strSetID, strTnAMsg, strToolTip As String
            Dim intExPOMoreDetails, intExPOTeamDetails, intExPOItemDetails, intExPOVerifiedDetails, intExPIDetails, intExLCDetails, intExTermDetails, intExShowPOTnA As FrontCommon.FormContentShow
            Dim intExShowDeliveryDates, intExShowExtensions, intExShowCommission, intExShowVoyage, intExShowItemHeader As FrontCommon.FormContentShow
            Dim blnMultiCustomer, blnMultiVendor, blnCanEditDates, blnCanEditExtend, blnCanEditVoyage, bRowEdit, bVal, blnIsTnAOwner, blnCanTnA, blnCanReviseTnA, blnCanAddActivity, blnCanEditItemHeader As Boolean
            Dim dtItem As DataTable


            ' ---------------- Initialize Variables ----------------------------------------------------
            If intPOMode < 1 Then
                intExPOMoreDetails = FrontObject.GetFormConfig(dtFormConfig, "POMoreDetails")
                intExPOTeamDetails = FrontObject.GetFormConfig(dtFormConfig, "POTeamDetails")
                intExPOItemDetails = FrontObject.GetFormConfig(dtFormConfig, "POItemDetails")
                intExPOVerifiedDetails = FrontObject.GetFormConfig(dtFormConfig, "POVerifiedDetails")
                intExPIDetails = FrontObject.GetFormConfig(dtFormConfig, "PIDetails")
                intExLCDetails = FrontObject.GetFormConfig(dtFormConfig, "LCDetails")
                intExTermDetails = FrontObject.GetFormConfig(dtFormConfig, "TermDetails")
            ElseIf intPOMode = 1 Then
                intExShowDeliveryDates = FrontObject.GetFormConfig(dtFormConfig, "DeliveryDates")
                intExShowExtensions = FrontObject.GetFormConfig(dtFormConfig, "Extensions")
                intExShowCommission = FrontObject.GetFormConfig(dtFormConfig, "Commission")
                intExShowVoyage = FrontObject.GetFormConfig(dtFormConfig, "Voyage")
                intExShowItemHeader = FrontObject.GetFormConfig(dtFormConfig, "ItemHeader")
            ElseIf intPOMode = 10 Then
                intExShowPOTnA = FrontObject.GetFormConfig(dtFormConfig, "POTnA")
            End If
            ' ------------------------------------------------------------------------------------------

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ================ Heading ==========================================================================================
            ' ---------------- Row 1 -------------------------------------------------------------------
            iTotalCount = 6
            Response.Write("<tr>")
            Response.Write("<td nowrap width='6%' colspan='6' rowspan='3' align='center' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")

            If intPOMode < 1 Then
                ' PO Details
                strShowNoShowValue = "name='exHdrPOMoreDetails' id='exHdrPOMoreDetails' style='display: " & IIf(intExPOMoreDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                If (intExPOMoreDetails <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 3
                Response.Write("<td " & strShowNoShowValue & " nowrap width='3%' colspan='3' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>PO Details</td>")
                Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "POMoreDetails" & Chr(34) & ")' " & _
                    " nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write("</td>")

                ' Team Details
                strShowNoShowValue = "name='exHdrPOTeamDetails' id='exHdrPOTeamDetails' style='display: " & IIf(intExPOTeamDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                If (intExPOTeamDetails <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 2
                Response.Write("<td " & strShowNoShowValue & " nowrap width='2%' colspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>Team Details</td>")
                Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "POTeamDetails" & Chr(34) & ")' " & _
                    " nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write("</td>")

                ' Item Details
                strShowNoShowValue = "name='exHdrPOItemDetails' id='exHdrPOItemDetails' style='display: " & IIf(intExPOItemDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                If (intExPOItemDetails <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 9
                Response.Write("<td " & strShowNoShowValue & " nowrap width='9%' colspan='9' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>Item Details</td>")
                Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "POItemDetails" & Chr(34) & ")' " & _
                    " nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write("</td>")

                ' PO Verified On
                strShowNoShowValue = "name='exHdrPOVerifiedDetails' id='exHdrPOVerifiedDetails' style='display: " & IIf(intExPOVerifiedDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                If (intExPOVerifiedDetails <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 2
                Response.Write("<td " & strShowNoShowValue & " nowrap width='2%' colspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>PO Verified</td>")
                Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "POVerifiedDetails" & Chr(34) & ")' " & _
                    " nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write("</td>")

                ' PI Details
                strShowNoShowValue = "name='exHdrPIDetails' id='exHdrPIDetails' style='display: " & IIf(intExPIDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                If (intExPIDetails <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 7
                Response.Write("<td " & strShowNoShowValue & " nowrap width='8%' colspan='8' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>PI Details</td>")
                Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "PIDetails" & Chr(34) & ")' " & _
                    " nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write("</td>")

                ' LC Details
                strShowNoShowValue = "name='exHdrLCDetails' id='exHdrLCDetails' style='display: " & IIf(intExLCDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                If (intExLCDetails <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 8
                Response.Write("<td " & strShowNoShowValue & " nowrap width='8%' colspan='8' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>LC Details</td>")
                Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "LCDetails" & Chr(34) & ")' " & _
                    " nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write("</td>")

                ' Term Details
                strShowNoShowValue = "name='exHdrTermDetails' id='exHdrTermDetails' style='display: " & IIf(intExTermDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                If (intExTermDetails <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 4
                Response.Write("<td " & strShowNoShowValue & " nowrap width='4%' colspan='4' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>Term Details</td>")
                Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "TermDetails" & Chr(34) & ")' " & _
                    " nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write("</td>")
            Else
                iTotalCount += 7
                Response.Write("<td nowrap colspan='7' rowspan='3' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>Item<br />Description</td>")
                If intPOMode = 1 Then
                    ' Delivery Dates
                    strShowNoShowValue = "name='exHdrDeliveryDates' id='exHdrDeliveryDates' style='display: " & IIf(intExShowDeliveryDates = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    If (intExShowDeliveryDates <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 9
                    Response.Write("<td " & strShowNoShowValue & " nowrap width='9%' colspan='9' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                    Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>Delivery Dates</td>")
                    Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "DeliveryDates" & Chr(34) & ")' " & _
                        " nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                    Response.Write("</tr>")
                    Response.Write("</table>")
                    Response.Write("</td>")

                    ' Extensions
                    strShowNoShowValue = "name='exHdrExtensions' id='exHdrExtensions' style='display: " & IIf(intExShowExtensions = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    If (intExShowExtensions <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 5
                    Response.Write("<td " & strShowNoShowValue & " nowrap width='5%' colspan='5' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                    Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>Extensions</td>")
                    Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Extensions" & Chr(34) & ")' nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                    Response.Write("</tr>")
                    Response.Write("</table>")
                    Response.Write("</td>")

                    ' Commission
                    If blnCommission Then
                        strShowNoShowValue = "name='exHdrCommission' id='exHdrCommission' style='display: " & IIf(intExShowCommission = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                        If (intExShowCommission <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 3
                        Response.Write("<td " & strShowNoShowValue & " nowrap width='3%' colspan='3' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                        Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                        Response.Write("<tr>")
                        Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>Commission")
                        'Response.Write("&nbsp;<img style='cursor: pointer' alt='Get Commission %age' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif' onclick='javascript:GetCommissionPercentage()' /></td>")
                        Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Commission" & Chr(34) & ")' nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                        Response.Write("</tr>")
                        Response.Write("</table>")
                        Response.Write("</td>")
                    End If

                    ' Voyage
                    strShowNoShowValue = "name='exHdrVoyage' id='exHdrVoyage' style='display: " & IIf(intExShowVoyage = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    If (intExShowVoyage <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 5
                    Response.Write("<td " & strShowNoShowValue & " nowrap width='5%' colspan='5' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                    Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>Voyage</td>")
                    Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Voyage" & Chr(34) & ")' " & _
                        " nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                    Response.Write("</tr>")
                    Response.Write("</table>")
                    Response.Write("</td>")

                    ' Item Header
                    strShowNoShowValue = "name='exHdrItemHeader' id='exHdrItemHeader' style='display: " & IIf(intExShowItemHeader = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    If (intExShowItemHeader <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 2
                    Response.Write("<td " & strShowNoShowValue & " nowrap width='2%' colspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                    Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>Item Header</td>")
                    Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ItemHeader" & Chr(34) & ")' " & _
                        " nowrap align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                    Response.Write("</tr>")
                    Response.Write("</table>")
                    Response.Write("</td>")
                ElseIf intPOMode = 10 Then
                    ' PO TnA
                    strShowNoShowValue = "name='exHdrPOTnA' id='exHdrPOTnA' style='display: " & IIf(intExShowPOTnA = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    If (intExShowPOTnA <> FrontCommon.FormContentShow.NoShow) Then iTotalCount += 6
                    Response.Write("<td " & strShowNoShowValue & " nowrap width='60%' colspan='6' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
                    Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='99%' align='center' valign='middle' class='SmallCaps questext2 Bold'>T n A</td>")
                    Response.Write("<td nowrap width='1%' onclick='javascript:CloseTree(" & Chr(34) & "POTnA" & Chr(34) & ")' align='center' valign='middle' style='cursor: pointer' class='AncHomePage'>&nbsp;x&nbsp;</td>")
                    Response.Write("</tr>")
                    Response.Write("</table>")
                    Response.Write("</td>")
                End If
            End If
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Row 2 -------------------------------------------------------------------
            Response.Write("<tr>")
            If intPOMode < 1 Then
                ' PO Details
                strShowNoShowValue = "name='exHdrPOMoreDetails' id='exHdrPOMoreDetails' style='display: " & IIf(intExPOMoreDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Customer</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Vendor</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>Season</td>")

                ' Team Details
                strShowNoShowValue = "name='exHdrPOTeamDetails' id='exHdrPOTeamDetails' style='display: " & IIf(intExPOTeamDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>M R</td>")

                ' Item Details
                strShowNoShowValue = "name='exHdrPOItemDetails' id='exHdrPOItemDetails' style='display: " & IIf(intExPOItemDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " nowrap width='4%' colspan='4' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Reference</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='4%' colspan='3' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Particulars</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' rowspan='2' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Qty</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' rowspan='2' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>Delivery</td>")

                ' PO Verification Details
                strShowNoShowValue = "name='exHdrPOVerifiedDetails' id='exHdrPOVerifiedDetails' style='display: " & IIf(intExPOVerifiedDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='2' align='right' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>")
                Response.Write("<input type='checkbox' id='chkPOVerifiedON' name='chkPOVerifiedON' value='1' " & IIf(blnEdit, "onclick='OnClickCheckALL(" & Chr(34) & "POVerifiedON" & Chr(34) & ",1)'", "disabled") & " />")
                Response.Write("</td>")

                '' Verified ON
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>Verified ON</td>")

                ' PI Details
                strShowNoShowValue = "name='exHdrPIDetails' id='exHdrPIDetails' style='display: " & IIf(intExPIDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='2' align='right' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>")
                Response.Write("<input type='checkbox' id='chkPIDetails' name='chkPIDetails' value='1' " & IIf(blnEdit, "onclick='OnClickCheckALL(" & Chr(34) & "PIDetails" & Chr(34) & ",11)'", "disabled") & " />")
                Response.Write("</td>")

                ' PI Received ON
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Received ON</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>PI Date</td>")
                Response.Write("<td " & strShowNoShowValue & " colspan='2' nowrap width='2%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>PI Number</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Modified ON</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Sent ON</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='2%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>")
                Response.Write("Vendor's Bank")
                Response.Write("<input type='hidden' name='hdPIVendorBankID' id='hdPIVendorBankID' value='' />")
                Response.Write("<input type='button' name='btnPIVendorBank' id='btnPIVendorBank' value='' style='width:0px;height:0px;visibility:hidden' " & _
                    " onclick='OnChangeHeader(" & Chr(34) & "PIVendorBank" & Chr(34) & "," & Chr(34) & "PIDetails" & Chr(34) & "," & Chr(34) & "H" & Chr(34) & ",18)' />")
                Response.Write("</td>")

                ' LC Details
                strShowNoShowValue = "name='exHdrLCDetails' id='exHdrLCDetails' style='display: " & IIf(intExLCDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='2' align='right' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>")
                Response.Write("<input type='checkbox' id='chkLCDetails' name='chkLCDetails' value='1' " & IIf(blnEdit, "onclick='OnClickCheckALL(" & Chr(34) & "LCDetails" & Chr(34) & ",21)'", "disabled") & " />")
                Response.Write("</td>")

                ' LC Received ON
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Not Required</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Expected ON</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Received ON</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>LC Number</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Date of Issue</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>Expiry ON</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap width='2%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>")
                Response.Write("Customer's Bank")
                Response.Write("<input type='hidden' name='hdLCCustomerBankID' id='hdLCCustomerBankID' value='' />")
                Response.Write("<input type='button' name='btnLCCustomerBank' id='btnLCCustomerBank' value='' style='width:0px;height:0px;visibility:hidden' " & _
                    " onclick='OnChangeHeader(" & Chr(34) & "LCCustomerBank" & Chr(34) & "," & Chr(34) & "LCDetails" & Chr(34) & "," & Chr(34) & "H" & Chr(34) & ",28)' />")
                Response.Write("</td>")

                ' Term Details
                strShowNoShowValue = "name='exHdrTermDetails' id='exHdrTermDetails' style='display: " & IIf(intExTermDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='2' align='right' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>")
                Response.Write("<input type='checkbox' id='chkTermDetails' name='chkTermDetails' value='1' " & IIf(blnEdit, "onclick='OnClickCheckALL(" & Chr(34) & "TermDetails" & Chr(34) & ",31)'", "disabled") & " />")
                Response.Write("</td>")

                ' Price Term
                Response.Write("<td " & strShowNoShowValue & " nowrap width='2%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>")
                Response.Write("Price Term")
                Response.Write("<input type='hidden' name='hdTermPriceID' id='hdTermPriceID' value='' />")
                Response.Write("<input type='button' name='btnTermPrice' id='btnTermPrice' value='' style='width:0px;height:0px;visibility:hidden' " & _
                    " onclick='OnChangeHeader(" & Chr(34) & "TermPrice" & Chr(34) & "," & Chr(34) & "TermDetails" & Chr(34) & "," & Chr(34) & "H" & Chr(34) & ",32)' />")
                Response.Write("</td>")

                ' Payment Term
                Response.Write("<td " & strShowNoShowValue & " nowrap width='2%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>")
                Response.Write("Payment Term")
                Response.Write("<input type='hidden' name='hdTermPaymentID' id='hdTermPaymentID' value='' />")
                Response.Write("<input type='button' name='btnTermPayment' id='btnTermPayment' value='' style='width:0px;height:0px;visibility:hidden' " & _
                    " onclick='OnChangeHeader(" & Chr(34) & "TermPayment" & Chr(34) & "," & Chr(34) & "TermDetails" & Chr(34) & "," & Chr(34) & "H" & Chr(34) & ",33)' />")
                Response.Write("</td>")

                ' Shipment Term
                Response.Write("<td " & strShowNoShowValue & " nowrap width='2%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>")
                Response.Write("Shipment Term")
                Response.Write("<input type='hidden' name='hdTermShipmentID' id='hdTermShipmentID' value='' />")
                Response.Write("<input type='button' name='btnTermShipment' id='btnTermShipment' value='' style='width:0px;height:0px;visibility:hidden' " & _
                    " onclick='OnChangeHeader(" & Chr(34) & "TermShipment" & Chr(34) & "," & Chr(34) & "TermDetails" & Chr(34) & "," & Chr(34) & "H" & Chr(34) & ",34)' />")
                Response.Write("</td>")
            Else
                If intPOMode = 1 Then
                    ' ---- Delivery Dates ---------------------------------------------------------
                    strShowNoShowValue = "name ='exHdrDeliveryDates' id='exHdrDeliveryDates' style='display: " & IIf(intExShowDeliveryDates = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                    Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkDeliveryDates' name='chkDeliveryDates' value='1' " & IIf(blnEdit, "onclick='OnClickCheckALL(" & Chr(34) & "DeliveryDates" & Chr(34) & ", 100)'", "disabled") & " />")
                    Response.Write("</td>")

                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>TnA<br />End</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & "</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & "</td>")
                    ' -----------------------------------------------------------------------------

                    ' ---- Extensions -------------------------------------------------------------
                    strShowNoShowValue = "name ='exHdrExtensions' id='exHdrExtensions' style='display: " & IIf(intExShowExtensions = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                    Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkExtensions' name='chkExtensions' " & IIf((blnExtend OrElse blnExtendMulti), "onclick='OnClickCheckALL(" & Chr(34) & "Extensions" & Chr(34) & ", 110)'", "disabled") & " value='1' />")
                    Response.Write("</td>")
                    Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>#</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Delivery</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Ex-Factory</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold XXSmall'>Reason</td>")
                    ' -----------------------------------------------------------------------------

                    ' ---- Commission -------------------------------------------------------------
                    If blnCommission Then
                        strShowNoShowValue = "name ='exHdrCommission' id='exHdrCommission' style='display: " & IIf(intExShowCommission = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                        Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
                        Response.Write("<input type='checkbox' id='chkCommission' name='chkCommission' " & IIf(blnEdit, "onclick='OnClickCheckALL(" & Chr(34) & "Commission" & Chr(34) & ", 120)'", "disabled") & " value='1' />")
                        Response.Write("</td>")
                        Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Customer</td>")
                        Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold XXSmall'>Vendor</td>")
                    End If
                    ' -----------------------------------------------------------------------------

                    ' ---- Voyage -----------------------------------------------------------------
                    strShowNoShowValue = "name ='exHdrVoyage' id='exHdrVoyage' style='display: " & IIf(intExShowVoyage = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                    Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkVoyage' name='chkVoyage' " & IIf(blnEdit, "onclick='OnClickCheckALL(" & Chr(34) & "Voyage" & Chr(34) & ", 130)'", "disabled") & " value='1' />")
                    Response.Write("</td>")

                    ' Ship Via
                    Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Ship<br />&nbsp;&nbsp;&nbsp;&nbsp;Via")
                    Response.Write("<input type='hidden' name='hdShipViaID' id='hdShipViaID' value='' />")
                    Response.Write("<input type='button' name='btnShipVia' id='btnShipVia' value='' style='width:0px;height:0px;visibility:hidden' " & _
                        " onclick='OnChangeHeader(" & Chr(34) & "ShipVia" & Chr(34) & "," & Chr(34) & "Voyage" & Chr(34) & "," & Chr(34) & "H" & Chr(34) & ",131)' />")
                    Response.Write("</td>")

                    ' Port of Loading
                    Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Port of<br />&nbsp;&nbsp;&nbsp;&nbsp;Loading")
                    Response.Write("<input type='hidden' name='hdPortOfLoadID' id='hdPortOfLoadID' value='' />")
                    Response.Write("<input type='button' name='btnPortOfLoad' id='btnPortOfLoad' value='' style='width:0px;height:0px;visibility:hidden' " & _
                        " onclick='OnChangeHeader(" & Chr(34) & "PortOfLoad" & Chr(34) & "," & Chr(34) & "Voyage" & Chr(34) & "," & Chr(34) & "H" & Chr(34) & ",132)' />")
                    Response.Write("</td>")

                    ' Port of Discharge 
                    Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Port of<br />&nbsp;&nbsp;&nbsp;&nbsp;Discharge")
                    Response.Write("<input type='hidden' name='hdPortOfDischargeID' id='hdPortOfDischargeID' value='' />")
                    Response.Write("<input type='hidden' name='hdPortOfDischargeID2' id='hdPortOfDischargeID2' value='' />")
                    Response.Write("<input type='button' name='btnPortOfDischarge' id='btnPortOfDischarge' value='' style='width:0px;height:0px;visibility:hidden' " & _
                        " onclick='OnChangeHeader(" & Chr(34) & "PortOfDischarge" & Chr(34) & "," & Chr(34) & "Voyage" & Chr(34) & "," & Chr(34) & "H" & Chr(34) & ",133)' />")
                    Response.Write("</td>")

                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold XXSmall'>Final<br />Destination</td>")
                    ' -----------------------------------------------------------------------------

                    ' ---- Item Header -----------------------------------------------------------------
                    strShowNoShowValue = "name ='exHdrItemHeader' id='exHdrItemHeader' style='display: " & IIf(intExShowItemHeader = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                    Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkItemHeader' name='chkItemHeader' " & IIf(blnEdit, "onclick='OnClickCheckALL(" & Chr(34) & "ItemHeader" & Chr(34) & ", 150)'", "disabled") & " value='1' />")
                    Response.Write("</td>")

                    ' Item Repeat Status
                    Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Item Repeat<br />&nbsp;&nbsp;&nbsp;&nbsp;Status")
                    Response.Write("</td>")
                   ' -----------------------------------------------------------------------------
                ElseIf intPOMode = 10 Then
                    ' ---- T n A ------------------------------------------------------------------
                    strShowNoShowValue = "name ='exHdrPOTnA' id='exHdrPOTnA' style='display: " & IIf(intExShowPOTnA = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                    Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Item<br />Code</td>")
                    Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Item<br />Description</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Generate</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Add Activity</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Revise</td>")
                    Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold XXSmall'>End<Br />Date</td>")
                    ' -----------------------------------------------------------------------------
                End If
            End If
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Row 3 -------------------------------------------------------------------
            Response.Write("<tr>")
            If intPOMode < 1 Then
                ' PO Verified
                strShowNoShowValue = "name='exHdrPOVerifiedDetails' id='exHdrPOVerifiedDetails' style='display: " & IIf(intExPOVerifiedDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderRightSilver XXSmall Bold'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtPOVerifiedON", "hdPOVerifiedON", "", , True, , , , "OnChangeHeader(" & Chr(34) & "POVerifiedON" & Chr(34) & "," & Chr(34) & "POVerifiedON" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",1)"))
                Response.Write("<input type='hidden' name='hdPOVerifiedON2' id='hdPOVerifiedON2' value='' />")
                Response.Write("</td>")

                ' PI Details
                strShowNoShowValue = "name='exHdrPIDetails' id='exHdrPIDetails' style='display: " & IIf(intExPIDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                ' PI Received ON
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='left' valign='middle' class='silver BorderRightWhite XXSmall Bold'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtPIReceivedON", "hdPIReceivedON", "", , True, , , , "OnChangeHeader(" & Chr(34) & "PIReceivedON" & Chr(34) & "," & Chr(34) & "PIDetails" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",12)"))
                Response.Write("<input type='hidden' name='hdPIReceivedON2' id='hdPIReceivedON2' value='' />")
                Response.Write("</td>")

                ' PI Date
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='left' valign='middle' class='silver BorderRightWhite XXSmall Bold'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtPIDate", "hdPIDate", "", , True, , , , "OnChangeHeader(" & Chr(34) & "PIDate" & Chr(34) & "," & Chr(34) & "PIDetails" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",13)"))
                Response.Write("<input type='hidden' name='hdPIDate2' id='hdPIDate2' value='' />")
                Response.Write("</td>")

                ' PI No
                Response.Write("<td " & strShowNoShowValue & " colspan='2' nowrap width='2%' align='left' valign='middle' class='silver BorderRightWhite XXSmall Bold'>")
                Response.Write("<input type='text' name='txtPINo' id='txtPINo' value='' onblur='OnChangeHeader(" & Chr(34) & "PINo" & Chr(34) & "," & Chr(34) & "PIDetails" & Chr(34) & "," & Chr(34) & "C" & Chr(34) & ",14)' class='InputBorder questext2' style='width:96%; height: 16px; background-color: transparent' />")
                Response.Write("<input type='hidden' name='hdPINo2' id='hdPINo2' value='' />")
                Response.Write("</td>")

                ' PI Modified On
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='left' valign='middle' class='silver BorderRightWhite XXSmall Bold'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtPIModifiedON", "hdPIModifiedON", "", , True, , , , "OnChangeHeader(" & Chr(34) & "PIModifiedON" & Chr(34) & "," & Chr(34) & "PIDetails" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",15)"))
                Response.Write("<input type='hidden' name='hdPIModifiedON2' id='hdPIModifiedON2' value='' />")
                Response.Write("</td>")

                ' PI Sent On
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='left' valign='middle' class='silver BorderRightWhite XXSmall Bold'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtPISentON", "hdPISentON", "", , True, , , , "OnChangeHeader(" & Chr(34) & "PISentON" & Chr(34) & "," & Chr(34) & "PIDetails" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",16)"))
                Response.Write("<input type='hidden' name='hdPISentON2' id='hdPISentON2' value='' />")
                Response.Write("</td>")

                ' Vendor's Bank
                Response.Write("<td " & strShowNoShowValue & " id='tbPIVendorBank' name = 'tbPIVendorBank' nowrap width='1%' align='left' valign='middle' class='silver BorderRightSilver XXSmall Bold'>")
                Response.Write("<span name='spnPIVendorBank' id='spnPIVendorBank' style='visibility:hidden'>")
                Response.Write("<input type='text' name='txtPIVendorBank' id = 'txtPIVendorBank' value = '' " & _
                     " readonly class='InputNoBorder questext2' style='width:80%; height: 16px; background-color: transparent' />")
                Response.Write("<img style='cursor: pointer' alt='Select Vendor Bank' name='imgPIVendorBank' id='imgPIVendorBank' " & _
                    " onclick='OpenBankHelpHeader(" & Chr(34) & "PIVendorBank" & Chr(34) & ", POLogisticDetails_VendorID)' " & _
                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                Response.Write("</span></td>")

                ' LC Details
                strShowNoShowValue = "name='exHdrLCDetails' id='exHdrLCDetails' style='display: " & IIf(intExLCDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                ' LC Not Required
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite XXSmall Bold'>")
                Response.Write("<input type='checkbox' id='txtLCNotRequired' name='txtLCNotRequired' value='1' onclick='OnChangeHeader(" & Chr(34) & "LCNotRequired" & Chr(34) & "," & Chr(34) & "LCDetails" & Chr(34) & "," & Chr(34) & "B" & Chr(34) & ",22)' />")
                Response.Write("<input type='hidden' name='hdLCNotRequired2' id='hdLCNotRequired2' value='0' />")
                Response.Write("</td>")

                ' LC Expected ON
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1' align='left' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtLCExpectedON", "hdLCExpectedON", "", , True, , , , "OnChangeHeader(" & Chr(34) & "LCExpectedON" & Chr(34) & "," & Chr(34) & "LCDetails" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",23)"))
                Response.Write("<input type='hidden' name='hdLCExpectedON2' id='hdLCExpectedON2' value='' />")
                Response.Write("</td>")

                ' LC Received ON
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1' align='left' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtLCReceivedON", "hdLCReceivedON", "", , True, , , , "OnChangeHeader(" & Chr(34) & "LCReceivedON" & Chr(34) & "," & Chr(34) & "LCDetails" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",24)"))
                Response.Write("<input type='hidden' name='hdLCReceivedON2' id='hdLCReceivedON2' value='' />")
                Response.Write("</td>")

                ' LC No
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='left' valign='middle' class='silver BorderRightWhite XXSmall Bold'>")
                Response.Write("<input type='text' name='txtLCNo' id='txtLCNo' value='' onblur='OnChangeHeader(" & Chr(34) & "LCNo" & Chr(34) & "," & Chr(34) & "LCDetails" & Chr(34) & "," & Chr(34) & "C" & Chr(34) & ",25)' class='InputBorder questext2' style='width:96%; height: 16px; background-color: transparent' />")
                Response.Write("<input type='hidden' name='hdLCNo2' id='hdLCNo2' value='' />")
                Response.Write("</td>")

                ' LC Date
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1' align='left' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtLCDate", "hdLCDate", "", , True, , , , "OnChangeHeader(" & Chr(34) & "LCDate" & Chr(34) & "," & Chr(34) & "LCDetails" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",26)"))
                Response.Write("<input type='hidden' name='hdLCDate2' id='hdLCDate2' value='' />")
                Response.Write("</td>")

                ' LC Exipry ON
                Response.Write("<td " & strShowNoShowValue & " nowrap width='1' align='left' valign='middle' class='silver BorderTopWhite BorderRightSilver XXSmall Bold'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtLCExpiryON", "hdLCExpiryON", "", , True, , , , "OnChangeHeader(" & Chr(34) & "LCExpiryON" & Chr(34) & "," & Chr(34) & "LCDetails" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",27)"))
                Response.Write("<input type='hidden' name='hdLCExpiryON2' id='hdLCExpiryON2' value='' />")
                Response.Write("</td>")

                ' Customer's Bank
                Response.Write("<td " & strShowNoShowValue & " id='tdLCCustomerBank' name = 'tdLCCustomerBank' nowrap width='1%' align='left' valign='middle' class='silver BorderRightSilver XXSmall Bold'>")
                Response.Write("<span name='spnLCCustomerBank' id='spnLCCustomerBank' style='visibility:hidden'>")
                Response.Write("<input type='text' name='txtLCCustomerBank' id = 'txtLCCustomerBank' value = '' " & _
                     " readonly class='InputNoBorder questext2' style='width:80%; height: 16px; background-color: transparent' />")
                Response.Write("<img style='cursor: pointer' alt='Select Customer Bank' name='imgLCCustomerBank' id='imgLCCustomerBank' " & _
                    " onclick='OpenBankHelpHeader(" & Chr(34) & "LCCustomerBank" & Chr(34) & ", POLogisticDetails_CustomerID)' " & _
                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                Response.Write("</span></td>")

                ' Term Details
                strShowNoShowValue = "name='exHdrTermDetails' id='exHdrTermDetails' style='display: " & IIf(intExTermDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                ' Price Term
                Response.Write("<td " & strShowNoShowValue & " id='tdTermPrice' name = 'tdTermPrice' nowrap width='1%' align='left' valign='middle' class='silver BorderRightSilver XXSmall Bold'>")
                Response.Write("<span name='spnTermPrice' id='spnTermPrice'>")
                Response.Write("<input type='text' name='txtTermPrice' id = 'txtTermPrice' value = '' " & _
                     " readonly class='InputNoBorder questext2' style='width:80%; height: 16px; background-color: transparent' />")
                Response.Write("<img style='cursor: pointer' alt='Select Price term' name='imgTermPrice' id='imgTermPrice' " & _
                    " onclick='OpenHelpHeader(" & Chr(34) & "7" & Chr(34) & ", " & Chr(34) & "TermPrice" & Chr(34) & ")' " & _
                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                Response.Write("</span></td>")

                ' Payment Term
                Response.Write("<td " & strShowNoShowValue & " id='tdTermPayment' name = 'tdTermPayment' nowrap width='1%' align='left' valign='middle' class='silver BorderRightSilver XXSmall Bold'>")
                Response.Write("<span name='spnTermPayment' id='spnTermPayment'>")
                Response.Write("<input type='text' name='txtTermPayment' id = 'txtTermPayment' value = '' " & _
                     " readonly class='InputNoBorder questext2' style='width:80%; height: 16px; background-color: transparent' />")
                Response.Write("<img style='cursor: pointer' alt='Select Payment term' name='imgTermPayment' id='imgTermPayment' " & _
                    " onclick='OpenHelpHeader(" & Chr(34) & "224" & Chr(34) & ", " & Chr(34) & "TermPayment" & Chr(34) & ")' " & _
                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                Response.Write("</span></td>")

                ' Shipment Term
                Response.Write("<td " & strShowNoShowValue & " id='tdTermShipment' name = 'tdTermShipment' nowrap width='1%' align='left' valign='middle' class='silver BorderRightSilver XXSmall Bold'>")
                Response.Write("<span name='spnTermShipment' id='spnTermShipment'>")
                Response.Write("<input type='text' name='txtTermShipment' id = 'txtTermShipment' value = '' " & _
                     " readonly class='InputNoBorder questext2' style='width:80%; height: 16px; background-color: transparent' />")
                Response.Write("<img style='cursor: pointer' alt='Select Shipment term' name='imgTermShipment' id='imgTermShipment' " & _
                    " onclick='OpenHelpHeader(" & Chr(34) & "220" & Chr(34) & ", " & Chr(34) & "TermShipment" & Chr(34) & ")' " & _
                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                Response.Write("</span></td>")
            Else
                If intPOMode = 1 Then
                    ' ---- Delivery Dates ---------------------------------------------------------
                    strShowNoShowValue = "name ='exHdrDeliveryDates' id='exHdrDeliveryDates' style='display: " & IIf(intExShowDeliveryDates = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
                    If blnEdit Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtDeliveryDt", "hdDeliveryDt", "", , , , , , "OnChangeHeader(" & Chr(34) & "DeliveryDt" & Chr(34) & "," & Chr(34) & "DeliveryDates" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",101)", , , , "questext2 silver"))
                        Response.Write("<input type='hidden' id='hdDeliveryDt2' name='hdDeliveryDt2' value='' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
                    If blnEdit Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtConfirmDelDt", "hdConfirmDelDt", "", , , , , , "OnChangeHeader(" & Chr(34) & "ConfirmDelDt" & Chr(34) & "," & Chr(34) & "DeliveryDates" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",102)", , , , "questext2 silver"))
                        Response.Write("<input type='hidden' id='hdConfirmDelDt2' name='hdConfirmDelDt2' value='' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
                    If blnEdit Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtShipTargetDt", "hdShipTargetDt", "", , , , , , "OnChangeHeader(" & Chr(34) & "ShipTargetDt" & Chr(34) & "," & Chr(34) & "DeliveryDates" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",103)", , , , "questext2 silver"))
                        Response.Write("<input type='hidden' id='hdShipTargetDt2' name='hdShipTargetDt2' value='' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
                    If blnEdit Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtExFactory", "hdExFactory", "", , , , , , "OnChangeHeader(" & Chr(34) & "ExFactory" & Chr(34) & "," & Chr(34) & "DeliveryDates" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",104)", , , , "questext2 silver"))
                        Response.Write("<input type='hidden' id='hdExFactory2' name='hdExFactory2' value='' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
                    If blnEdit Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtETDDate", "hdETDDate", "", , , , , , "OnChangeHeader(" & Chr(34) & "ETDDate" & Chr(34) & "," & Chr(34) & "DeliveryDates" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",106)", , , , "questext2 silver"))
                        Response.Write("<input type='hidden' id='hdETDDate2' name='hdETDDate2' value='' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
                    If blnEdit Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtInDCDate", "hdInDCDate", "", , , , , , "OnChangeHeader(" & Chr(34) & "InDCDate" & Chr(34) & "," & Chr(34) & "DeliveryDates" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",107)", , , , "questext2 silver"))
                        Response.Write("<input type='hidden' id='hdInDCDate2' name='hdInDCDate2' value='' />")
                    Else
                        Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightSilver questext2 Bold XXSmall'>")
                    If blnEdit Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtInStoreDate", "hdInStoreDate", "", , , , , , "OnChangeHeader(" & Chr(34) & "InStoreDate" & Chr(34) & "," & Chr(34) & "DeliveryDates" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",108)", , , , "questext2 silver"))
                        Response.Write("<input type='hidden' id='hdInStoreDate2' name='hdInStoreDate2' value='' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                    ' -----------------------------------------------------------------------------

                    ' ---- Extensions -------------------------------------------------------------
                    strShowNoShowValue = "name ='exHdrExtensions' id='exHdrExtensions' style='display: " & IIf(intExShowExtensions = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                    ' Extended Date
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
                    If blnEdit Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtExtendedDt", "hdExtendedDt", "", , , , , , "OnChangeHeader(" & Chr(34) & "ExtendedDt" & Chr(34) & "," & Chr(34) & "Extensions" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",111)", , , , "questext2 silver"))
                        Response.Write("<input type='hidden' id='hdExtendedDt2' name='hdExtendedDt2' value='' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Ex - Factory
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
                    If blnEdit Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtExExFactoryDt", "hdExExFactoryDt", "", , , , , , "OnChangeHeader(" & Chr(34) & "ExExFactoryDt" & Chr(34) & "," & Chr(34) & "Extensions" & Chr(34) & "," & Chr(34) & "D" & Chr(34) & ",112)", , , , "questext2 silver"))
                        Response.Write("<input type='hidden' id='hdExExFactoryDt2' name='hdHExExFactoryDt2' value='' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Reason
                    Response.Write("<td " & strShowNoShowValue & " nowrap width='2%' align='left' valign='middle' class='silver BorderRightSilver XXSmall Bold'>")
                    If blnEdit Then
                        Response.Write("<input type='text' name='txtExReason' id='txtExReason' value='' " & _
                             " onblur='OnChangeHeader(" & Chr(34) & "ExReason" & Chr(34) & "," & Chr(34) & "Extensions" & Chr(34) & "," & Chr(34) & "C" & Chr(34) & ",113)' class='InputBorder questext2' style='width:90%; height: 16px; background-color: transparent' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                    ' -----------------------------------------------------------------------------

                    ' ---- Commission -------------------------------------------------------------
                    Dim sCboCusCom As String = ""
                    Dim cboCount As Integer
                    If blnCommission Then
                        strShowNoShowValue = "name ='exHdrCommission' id='exHdrCommission' style='display: " & IIf(intExShowCommission = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                        Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
                        If blnEdit Then
                            If blnChangeCommType Then
                                sCboCusCom = FrontObject.BuildHTMLCombo("~|%~0|Amt~1", "CboCAmtType", "", "ResetCommissionType(this.id, true," & Chr(34) & "txtCommissionCustomerPage" & Chr(34) & ")", cboCount, , "45px")
                            End If
                            Response.Write(sCboCusCom)
                            Response.Write("<input type='text' name='txtCommissionCustomerPage' id='txtCommissionCustomerPage' value='' " & _
                                 " onblur='OnChangeHeader(" & Chr(34) & "CommissionCustomerPage" & Chr(34) & "," & Chr(34) & "Commission" & Chr(34) & "," & Chr(34) & "C" & Chr(34) & ",121," & Chr(34) & "CboCAmtType" & Chr(34) & ")' class='InputBorder questext2' style='width:70px; height: 16px; background-color: transparent' />")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightSilver questext2 Bold XXSmall'>")
                        If blnEdit Then
                            If blnChangeCommType Then
                                sCboCusCom = FrontObject.BuildHTMLCombo("~|%~0|Amt~1", "CboVAmtType", "", "ResetCommissionType(this.id, true," & Chr(34) & "txtCommissionVendorPage" & Chr(34) & ")", cboCount, , "45px")
                            End If
                            Response.Write(sCboCusCom)
                            Response.Write("<input type='text' name='txtCommissionVendorPage' id='txtCommissionVendorPage' value='' " & _
                                 " onblur='OnChangeHeader(" & Chr(34) & "CommissionVendorPage" & Chr(34) & "," & Chr(34) & "Commission" & Chr(34) & "," & Chr(34) & "C" & Chr(34) & ",122," & Chr(34) & "CboVAmtType" & Chr(34) & ")' class='InputBorder questext2' style='width:70px; height: 16px; background-color: transparent' />")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If
                    ' -----------------------------------------------------------------------------

                    ' ---- Voyage -----------------------------------------------------------------
                    strShowNoShowValue = "name ='exHdrVoyage' id='exHdrVoyage' style='display: " & IIf(intExShowVoyage = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                    ' Ship Via
                    Response.Write("<td " & strShowNoShowValue & " id='tdShipVia' name = 'tdShipVia' nowrap width='1%' align='left' valign='middle' class='silver BorderRightWhite XXSmall Bold'>")
                    If blnEdit Then
                        Response.Write("<input type='text' name='txtShipVia' id = 'txtShipVia' value = '' readonly class='InputNoBorder questext2' style='width:75%; height: 16px; background-color: transparent' />")
                        Response.Write("<img style='cursor: pointer' alt='Select Ship Via' name='imgShipVia' id='imgShipVia' " & _
                            " onclick='jsOpenHelp(" & Chr(34) & "225" & Chr(34) & ", " & Chr(34) & "txtShipVia" & Chr(34) & ", " & Chr(34) & "hdShipViaID" & Chr(34) & ", " & Chr(34) & "btnShipVia" & Chr(34) & ")' " & _
                            " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Port Of Loading
                    Response.Write("<td " & strShowNoShowValue & " id='tdPortOfLoad' name = 'tdPortOfLoad' nowrap width='1%' align='left' valign='middle' class='silver BorderRightWhite XXSmall Bold'>")
                    If blnEdit Then
                        Response.Write("<input type='text' name='txtPortOfLoad' id = 'txtPortOfLoad' value = '' readonly class='InputNoBorder questext2' style='width:78%; height: 16px; background-color: transparent' />")
                        Response.Write("<img style='cursor: pointer' alt='Select Port Of Loading' name='imgPortOfLoad' id='imgPortOfLoad' " & _
                            " onclick='jsOpenHelp(" & Chr(34) & "240" & Chr(34) & ", " & Chr(34) & "txtPortOfLoad" & Chr(34) & ", " & Chr(34) & "hdPortOfLoadID" & Chr(34) & ", " & Chr(34) & "btnPortOfLoad" & Chr(34) & ")' " & _
                            " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Port Of Discharge 
                    Response.Write("<td " & strShowNoShowValue & " id='tdPortOfDischarge' name = 'tdPortOfDischarge' nowrap width='1%' align='left' valign='middle' class='silver BorderRightWhite XXSmall Bold'>")
                    If blnEdit Then
                        Response.Write("<span name='spnPortOfDischarge' id='spnPortOfDischarge'>")
                        Response.Write("<input type='text' name='txtPortOfDischarge' id = 'txtPortOfDischarge' value = '' " & _
                             " readonly class='InputNoBorder questext2' style='width:78%; height: 16px; background-color: transparent' />")
                        Response.Write("<img style='cursor: pointer' alt='Select Port Of Discharge' name='imgPortOfDischarge' id='imgPortOfDischarge' " & _
                            " onclick='jsOpenHelp(" & Chr(34) & "240" & Chr(34) & ", " & Chr(34) & "txtPortOfDischarge" & Chr(34) & ", " & Chr(34) & "hdPortOfDischargeID" & Chr(34) & ", " & Chr(34) & "btnPortOfDischarge" & Chr(34) & ")' " & _
                            " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                        Response.Write("</span>")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Final Destination
                    Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='left' valign='middle' class='silver BorderRightSilver XXSmall Bold'>")
                    If blnEdit Then
                        Response.Write("<input type='text' name='txtDestination' id='txtDestination' value='' " & _
                             " onblur='OnChangeHeader(" & Chr(34) & "Destination" & Chr(34) & "," & Chr(34) & "Voyage" & Chr(34) & "," & Chr(34) & "C" & Chr(34) & ",134)' class='InputBorder questext2' style='width:96%; height: 16px; background-color: transparent' />")
                        Response.Write("<input type='hidden' name='hdDestination2' id='hdDestination2' value='' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                    ' -----------------------------------------------------------------------------

                    ' ---- Item Header -----------------------------------------------------------------
                    strShowNoShowValue = "name ='exHdrItemHeader' id='exHdrItemHeader' style='display: " & IIf(intExShowItemHeader = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                    ' Item Repeat Status
                    Response.Write("<td " & strShowNoShowValue & " id='tdItemRepeat' name = 'tdItemRepeat' nowrap width='1%' align='left' valign='middle' class='silver BorderRightWhite XXSmall Bold'>")
                    If blnEdit Then
                        Response.Write("<select name='cboItemRepeat' id='cboItemRepeat' valign='Top' onchange='javascript:OnChangeHeader_ItemRepeat()' style='font-size: x-small;  height: 22px; visibility: visible;'>")
                        Response.Write("	<option value=-1>[Not Selected]</option>")
                        Response.Write("	<option value=0>New Item</option>")
                        Response.Write("	<option value=1>Repeat Item</option>")
                        Response.Write("</select>")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                    ' -----------------------------------------------------------------------------
                ElseIf intPOMode = 10 Then
                    ' ---- T n A ------------------------------------------------------------------
                    strShowNoShowValue = "name ='exHdrPOTnA' id='exHdrPOTnA' style='display: " & IIf(intExShowPOTnA = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkPOItemDtlTnA' name='chkPOItemDtlTnA' " & IIf(blnCanPlanTnA, "onclick='OnClickCheckALL(" & Chr(34) & "POItemDtlTnA" & Chr(34) & ", 200)'", "disabled") & " value='1' />")
                    Response.Write("</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkPOItemDtlActivity' name='chkPOItemDtlActivity' " & IIf(blnCanPlanTnA, "onclick='OnClickCheckALL(" & Chr(34) & "POItemDtlActivity" & Chr(34) & ", 201)'", "disabled") & " value='1' />")
                    Response.Write("</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkPOItemDtlReviseTnA' name='chkPOItemDtlReviseTnA' " & IIf(blnCanPlanTnA, "onclick='OnClickCheckALL(" & Chr(34) & "POItemDtlReviseTnA" & Chr(34) & ", 202)'", "disabled") & " value='1' />")
                    Response.Write("</td>")
                    ' -----------------------------------------------------------------------------
                End If
            End If
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------
            ' ===================================================================================================================

            ' ======== Put Details ==============================================================================================
            iCanEdit = 0 : strCustomerIDs = "" : strVendorIDs = "" : iCount = 0
            intTnAUpCount = 0 : intReviseTnAUpCount = 0 : intAddActivityUpCount = 0
            For j = 0 To dtDtl.Rows.Count - 1
                ' ----- Initialize Variables ---------------------------------------
                intPOTypeID = Val(dtDtl.Rows(j).Item("POTypeID"))
                blnShowCustomer = intPOTypeID < 50
                blnShowVendor = intPOTypeID < 10 Or intPOTypeID > 40
                strPORef = IIf(Trim(dtDtl.Rows(j).Item("BuyerPONo")) <> "", Trim(dtDtl.Rows(j).Item("BuyerPONo")), IIf(Trim(dtDtl.Rows(j).Item("IIPONo")) <> "", Trim(dtDtl.Rows(j).Item("IIPONo")), FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("pRowID")), 3)))

                strAnchorPOEntry = "javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & IIf(intPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")"

                bRowEdit = blnEdit AndAlso Val(dtDtl.Rows(j).Item("TeamMode")) > 0 _
                    AndAlso (Val(dtDtl.Rows(j).Item("Status")) < 50 OrElse Val(dtDtl.Rows(j).Item("Status")) >= 70)
                blnMultiCustomer = dtDtl.DefaultView.ToTable(True, "CustomerID").Select("ISNULL(CustomerID,'')<>''").Length > 1
                blnMultiVendor = dtDtl.DefaultView.ToTable(True, "VendorID").Select("ISNULL(VendorID,'')<>''").Length > 1

                If bRowEdit Then
                    iCanEdit += 1
                    If InStr(strCustomerIDs, Trim(dtDtl.Rows(j).Item("CustomerID"))) < 1 Then
                        strCustomerIDs &= IIf(Trim(strCustomerIDs) <> "", "|", "") & Trim(dtDtl.Rows(j).Item("CustomerID"))
                    End If

                    If InStr(strVendorIDs, Trim(dtDtl.Rows(j).Item("VendorID"))) < 1 Then
                        strVendorIDs &= IIf(Trim(strVendorIDs) <> "", "|", "") & Trim(dtDtl.Rows(j).Item("VendorID"))
                    End If
                End If
                ' ------------------------------------------------------------------
                strSelect = "" : strJoin = ""

                If intPOMode < 1 Then
                    strJoin &= " FROM POHdr " & _
                    " LEFT JOIN POItemHdr Hdr on POHdr.pRowID = Hdr.POID "

                ElseIf intPOMode = 1 Then
                    strSelect &= " (SELECT Max(POItemDtl.EndDt) FROM POItemDtl WHERE POItemDtl.POItemHdrID = Hdr.pRowID) As MaxTnAEndDt, " & _
                        " POHdr.PaddingDays, ISNULL(shp.NumVal1, 0) as ShipTermDays, " & _
                        " ISNULL(Hdr.ShipModeID,'') as ShipModeID, ISNULL(gdShipVia.MainDescr, '') ShipMode, " & _
                        " ISNULL(Hdr.PortofLoadingID,'') as PortofLoadingID, ISNULL(gdLoading.MainDescr, '') as PortofLoading, " & _
                        " ISNULL(Hdr.PortofDischargeID,'') as PortofDischargeID, ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, ISNULL(Hdr.Destination,'') As Destination, " & _
                        " ISNULL(Hdr.CommissionCustomerPage, 0) as CommissionCustomerPage, ISNULL(Hdr.CommissionVendorPage, 0) as CommissionVendorPage, " & _
                        " ISNULL(Hdr.CustomerComAmtType,0) As CustomerComAmtType, ISNULL(Hdr.VendorComAmtType,0) As VendorComAmtType, " & _
                        " ISNULL(POHdr.DeptID,'') As DeptID, ISNULL(ItmHdr.ProdID,'') As ProductID, " & _
                        " ISNULL(POHdr.CustomerID,'') As CustomerID, ISNULL(POHdr.VendorID,'') As VendorID, " & _
                        " DateAdd(d, (DateDiff(d, POHdr.ReciptDate, ISNULL(Hdr.ExtendedDt, Hdr.ConfirmDelDt)) * " & (CommonFxn.Company.Company.Item("ExtensionPage") / 100) & "), ISNULL(Hdr.ExtendedDt, Hdr.ConfirmDelDt)) As MaxExtendedDt," & _
                        " (SELECT COUNT(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = Hdr.pRowID) As NoOfExtension, " & _
                        " ISNULL(Hdr.ItemRepeat,-1) As ItemRepeat, "

                    strJoin &= " FROM POItemHdr Hdr " & _
                       " INNER JOIN POHdr ON POHdr.pRowID = Hdr.POID " & _
                       " LEFT JOIN GenMst shp ON shp.pGenRowID = POHdr.ShipmentTerms " & _
                       " LEFT JOIN GenMst gdShipVia on gdShipVia.pGenRowID = Hdr.ShipModeID " & _
                       " LEFT JOIN GenMst gdLoading on gdLoading.pGenRowID = Hdr.PortOfLoadingID " & _
                       " LEFT JOIN GenMst gdDischarge on gdDischarge.pGenRowID = Hdr.PortOfDischargeID "

                ElseIf intPOMode = 10 Then

                    strSelect &= " POHdr.recAddDt As TnAGenerate_POEntryDt, getdate() As TnAGenerate_SystemDt, " & _
                     " ISNULL(POHdr.ReciptDate,POHdr.recAddDt) As TnAGenerate_POReceiptDt, " & _
                     " ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate,POHdr.recAddDt)) As TnAGenerate_BuyerPODt, " & _
                     " " & _
                     " ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt) As TnAGenerate_22_ConfirmDelDt, " & _
                     " ISNULL(Hdr.ShipTargetDt,ISNULL(Hdr.ETD,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt))) As TnAGenerate_23_ShipTargetDt, " & _
                     " ISNULL(Hdr.ETD,ISNULL(Hdr.ShipTargetDt,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt))) As TnAGenerate_25_ETD, " & _
                     " ISNULL(Hdr.ExFactory,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt)) As TnAGenerate_23_ExFactoryDt, "

                    strSelect &= " ISNULL(Dtl.pRowID,'') As POItemDtlRowID, ISNULL(DtlItm.ItemNo,'') As DtlItemNo, ISNULL(DtlItm.ItemDescr,'') As DtlItemDescr, " & _
                        " ISNULL(Dtl.ColorID,'') As DtlColorID, ISNULL(gdColor.MainDescr,'') As DtlColorDescr, ISNULL(DtlItm.ProdID,'') As DtlProductID, " & _
                        " ISNULL(DtlItm.TnAID,ISNULL(CUST.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) as TnAID, ISNULL(TnA.ProdRoute,'') As ProdRoute, " & _
                        " (SELECT Count(*) From POTnA actTnA " & _
                        "           WHERE actTnA.POItemDtlRowID = Dtl.pRowID " & _
                        "                   And actTnA.ActualDt is not Null And actTnA.recEnable = 1) As TnAActualDone," & _
                        " (SELECT Count(*) From POTnA comTnA " & _
                        "           Inner Join Comment c on c.ContextType='41' And c.ContextID = comTnA.pRowID " & _
                        "           Where comTnA.POItemDtlRowID = Dtl.pRowID) As TnAHasComments, " & _
                        " (SELECT Count(*) From POTnA comTnA " & _
                        "           Inner Join Enclosures c on c.ContextType='41' And c.ContextID = comTnA.pRowID " & _
                        "           Where comTnA.POItemDtlRowID = Dtl.pRowID) As TnAHasEnclosures, " & _
                        " (SELECT Count(*) From QRPOItemDtl qrDtl " & _
                        "           Where qrDtl.POItemDtlRowID = Dtl.pRowID) As QRPlanned, " & _
                        " (SELECT Count(*) From POTnA testTnA " & _
                        "           Inner Join POTnATesting t on t.POTnARowID = testTnA.pRowID " & _
                        "           Where testTnA.POItemDtlRowID = Dtl.pRowID) As TnAHasTests, " & _
                        " (SELECT Count(*) From POTnA subTnA " & _
                        "           Inner Join POTnASubActDtl t on t.POTnAID = subTnA.pRowID " & _
                        "           Where subTnA.POItemDtlRowID = Dtl.pRowID) As TnAHasSubActLog, " & _
                        " (SELECT Count(*) From POTnA chkTnA " & _
                        "           Inner Join POTnACheckList t on t.POTnAID = chkTnA.pRowID " & _
                        "           Where chkTnA.POItemDtlRowID = Dtl.pRowID) As TnAHasCheckList, " & _
                        " (SELECT Count(*) From POTnA prodTnA " & _
                        "           Where prodTnA.POItemDtlRowID = Dtl.pRowID " & _
                        "                   And prodTnA.ProdQty > 0 And prodTnA.recEnable = 1) As TnAHaveProdLog," & _
                        " Dtl.StartDt, Dtl.EndDt, ISNULL(dbo.GetPOTnAMessage(Dtl.pRowID, 0),'') As POTnAMessage, "

                    strJoin &= " FROM POItemDtl Dtl " & _
                     " INNER JOIN POItemHdr Hdr on Hdr.pRowID = Dtl.POItemHdrID " & _
                     " INNER JOIN POHdr ON POHdr.pRowID = Hdr.POID " & _
                     " INNER JOIN AssoHeader CUST on CUST.pRowID = POHdr.CustomerID " & _
                     " LEFT JOIN ItemMst DtlItm ON DtlItm.pRowID = Dtl.ItemID " & _
                     " LEFT JOIN GenMst gdProd On gdProd.pGenRowID = DtlItm.ProdID And gdProd.GenID ='035' " & _
                     " LEFT JOIN GenMst gdColor ON gdColor.pGenRowID = Dtl.ColorID And gdColor.GenID = '010' " & _
                     " LEFT JOIN TnAMasterRoute TnA On TnA.pRowID = ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,gdProd.ChrVal2)) "
                End If


                ' -- Load PO Item Details ------------------------------------------
                strQry = "SELECT ISNULL(Hdr.pRowID,'') As POItemHdrRowID,  " & _
                    " ISNULL(Hdr.HotStatus,0) As HotStatus, ISNULL(Hdr.Status, 0) As POItemHdrStatus, " & _
                    " ISNULL(Hdr.ItemID,'') as ItemID, ISNULL(ItmHdr.ItemNo, '') As ItemNo, ISNULL(ItmHdr.ItemDescr, '') As ItemDescr, " & _
                    " ISNULL(Hdr.ItemSet,'') As ItemSet, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.CustomerItemRef2,'') As CustomerItemRef2, " & _
                    " ISNULL(ItmHdr.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(genTheme.MainDescr,'') As Theme, " & _
                    " ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                    " " & strSelect & " " & _
                    " ISNULL(Hdr.Qty,0) As Qty, POHdr.ReciptDate, " & _
                    " Hdr.DeliveryDt, Hdr.ConfirmDelDt, ISNULL(Hdr.ShipTargetDt, Hdr.ConfirmDelDt) As ShipTargetDt, " & _
                    " Hdr.ETD, Hdr.ExFactory, Hdr.ExtendedDt, Hdr.InStoreDate, Hdr.InDCDate, " & _
                    " LatestDelDt = (CASE WHEN DATEDIFF(d, POHdr.ReciptDate, ISNULL(Hdr.ExtendedDt, ISNULL(Hdr.ConfirmDelDt, POHdr.ReciptDate)) ) > 0 THEN ISNULL(Hdr.ExtendedDt, ISNULL(Hdr.ConfirmDelDt, POHdr.ReciptDate)) ELSE POHdr.ReciptDate END) " & _
                    "  " & _
                    " " & strJoin & " " & _
                    " LEFT JOIN ItemMst ItmHdr On ItmHdr.pRowID = Hdr.ItemID " & _
                    " LEFT JOIN gdProduct gdProduct On gdProduct.pGenRowID = ItmHdr.ProdID " & _
                    " LEFT JOIN GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
                    " LEFT JOIN GenMst genTheme On genTheme.pGenRowID = ItmHdr.ThemeID And genTheme.GenID = '007' " & _
                    " WHERE POHdr.pRowID = '" & dtDtl.Rows(j).Item("pRowID") & "' " & _
                    " ORDER BY Hdr.pRowID "
                Dataset = CommonFxn.GetData(strQry)
                dtItem = Dataset.Tables(0)
                strSetID = ""
                ' ------------------------------------------------------------------
                For iLoop = 0 To dtItem.Rows.Count - 1
                    ' ----- Initialize Variables -----------------------------
                    If Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) <> "" Then
                        strAnchorPOItem = "javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & dtItem.Rows(iLoop).Item("POItemHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")"
                    Else : strAnchorPOItem = strAnchorPOEntry
                    End If
                    ' --------------------------------------------------------
                    ' Symbols
                    Response.Write("<tr>")

                    ' ----- Symbols and Icons --------------------------------
                    Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderLeftSilver BorderRight " & IIf(iLoop < 1, "BorderTopSilver", "") & " questext2'>")
                    If iLoop < 1 Then Response.Write(((j + 1) & "."))

                    Response.Write("<input type='hidden' name='hdPORowID_" & IIf(intPOMode < 1, j, iCount) & "' id='hdPORowID_" & IIf(intPOMode < 1, j, iCount) & "' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' />")
                    Response.Write("<input type='hidden' name='hdPORef_" & IIf(intPOMode < 1, j, iCount) & "' id='hdPORef_" & IIf(intPOMode < 1, j, iCount) & "' value='" & Trim(strPORef) & "' />")
                    Response.Write("<input type='hidden' name='hdPOMRTeam_" & IIf(intPOMode < 1, j, iCount) & "' id='hdPOMRTeam_" & IIf(intPOMode < 1, j, iCount) & "' value='" & Trim(dtDtl.Rows(j).Item("MRTeam")) & "' />")
                    Response.Write("<input type='hidden' name='hdPOTypeID_" & IIf(intPOMode < 1, j, iCount) & "' id='hdPOTypeID_" & IIf(intPOMode < 1, j, iCount) & "' value='" & intPOTypeID & "' />")

                    strValue = IIf(blnShowCustomer, Trim(dtItem.Rows(iLoop).Item("CustomerItemRef")), Trim(dtItem.Rows(iLoop).Item("VendorItemRef")))
                    If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(dtItem.Rows(iLoop).Item("ItemNo"), 2)
                    Response.Write("<input type='hidden' id='hdPOItemHdrItemRef_" & iCount & "' name='hdPOItemHdrItemRef_" & iCount & "' value='" & strValue & "' />")
                    Response.Write("<input type='hidden' id='hdPOItemHdrRowID_" & iCount & "' name='hdPOItemHdrRowID_" & iCount & "' value='" & Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) & "' />")

                    If intPOMode > 9 Then
                        Response.Write("<input type='hidden' id='hdPOItemDtlRowID_" & iCount & "' name='hdPOItemDtlRowID_" & iCount & "' value='" & dtItem.Rows(iLoop).Item("POItemDtlRowID") & "' />")
                        Response.Write("<input type='hidden' id='hdPOItemDtlItemRef_" & iCount & "' name='hdPOItemDtlItemRef_" & iCount & "' value='" & FrontObject.removeZeros(dtItem.Rows(iLoop).Item("DtlItemNo"), 2) & "' />")

                        Response.Write("<input type='hidden' name='hdTnAGenerate_POEntryDt_" & iCount & "' id='hdTnAGenerate_POEntryDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("TnAGenerate_POEntryDt")) & "' />")
                        Response.Write("<input type='hidden' name='hdTnAGenerate_POReceiptDt_" & iCount & "' id='hdTnAGenerate_POReceiptDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("TnAGenerate_POReceiptDt")) & "' />")
                        Response.Write("<input type='hidden' name='hdTnAGenerate_BuyerPODt_" & iCount & "' id='hdTnAGenerate_BuyerPODt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("TnAGenerate_BuyerPODt")) & "' />")
                        Response.Write("<input type='hidden' name='hdTnAGenerate_SystemDt_" & iCount & "' id='hdTnAGenerate_SystemDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("TnAGenerate_SystemDt")) & "' />")

                        Response.Write("<input type='hidden' name='hdTnAGenerate_21_DeliveryDt_" & iCount & "' id='hdTnAGenerate_21_DeliveryDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("DeliveryDt")) & "' />")
                        Response.Write("<input type='hidden' name='hdTnAGenerate_22_ConfirmDelDt_" & iCount & "' id='hdTnAGenerate_22_ConfirmDelDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("TnAGenerate_22_ConfirmDelDt")) & "' />")
                        Response.Write("<input type='hidden' name='hdTnAGenerate_23_ShipTargetDt_" & iCount & "' id='hdTnAGenerate_23_ShipTargetDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("TnAGenerate_23_ShipTargetDt")) & "' />")
                        Response.Write("<input type='hidden' name='hdTnAGenerate_25_ETD_" & iCount & "' id='hdTnAGenerate_25_ETD_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("TnAGenerate_25_ETD")) & "' />")
                        Response.Write("<input type='hidden' name='hdTnAGenerate_23_ExFactoryDt_" & iCount & "' id='hdTnAGenerate_23_ExFactoryDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("TnAGenerate_23_ExFactoryDt")) & "' />")
                    End If

                    Response.Write("&nbsp;</td>")

                    If iLoop < 1 Then
                        ' Status Icon
                        Response.Write("<td nowrap width='1%' rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderTopSilver questext2'>")
                        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0 Then
                            strValue = IIf(Val(dtDtl.Rows(j).Item("ColorID")) = 2, "green", IIf(Val(dtDtl.Rows(j).Item("ColorID")) = 1, "yellow", "red"))
                            Response.Write("&nbsp;<span style='background-color:" & strValue & "'>&nbsp;&nbsp;&nbsp;</span>&nbsp;")
                        End If
                        strValue = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                        strValue2 = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                        Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                        Response.Write("</td>")

                        ' Comment
                        strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," _
                            & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                            & Chr(34) & "51" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & " , " _
                            & Chr(34) & Chr(34) & " , " & Chr(34) & strCaptionBuyerPO & " No. - " & Replace(Trim(dtDtl.Rows(j).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                    & strCaptionTempPONo & " - " & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#39;") & "; " _
                                    & "PO ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "; " _
                                    & "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "; " _
                                    & "Vendor - " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & Chr(34) & ")"

                        intAllCommentCount = 0 : intUnreadCommentCount = 0
                        strValue1 = POFxn.GetCommentIcon("51", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                        strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                        Response.Write("<td nowrap width='1%' rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderTopSilver questext2'>")
                        Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                        Response.Write("</td>")

                        ' Enclosures
                        Response.Write("<td nowrap width='1%' rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderTopSilver questext2'>")
                        If dtDtl.Rows(j).Item("EnclCount") > 0 Then
                            strValue = strAnchorPOEntry
                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                            strValue2 = Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)"
                            Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        ' Link to Partners' site
                        Response.Write("<td nowrap width='1%' rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver questext2'>")
                        strValue = ""
                        If Trim(dtDtl.Rows(j).Item("BuyerPONo")) <> "" Then
                            strValue = FrontObject.GetPartnersURL("01", Trim(dtDtl.Rows(j).Item("CustomerID")), Trim(dtDtl.Rows(j).Item("VendorID")))
                        End If
                        If Trim(strValue) <> "" Then
                            strValue = Replace(Replace(strValue, "##NO##", Trim(dtDtl.Rows(j).Item("BuyerPONo"))), "'", "&#039;")
                            strValue = "javascript:window.open(" & Chr(34) & strValue & Chr(34) & ")"
                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wlink.gif"
                            Response.Write("<img style='CURSOR: pointer' alt='Open PO' title='Open PO' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' >")
                        Else
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        ' PO Ref
                        Response.Write("<td width='2%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2'>")
                        Response.Write("<input type='hidden' name='hdPOTeamMode_" & IIf(intPOMode < 1, j, iCount) & "' id='hdPOTeamMode_" & IIf(intPOMode < 1, j, iCount) & "' value='" & IIf(True OrElse Val(dtDtl.Rows(j).Item("Status")) <= 20, Trim(dtDtl.Rows(j).Item("IsCoordinator")), "") & "' />")
                        Response.Write("<a class='AncHomePage'  href='" & strAnchorPOEntry & "'>" & strPORef & "</a>&nbsp;</td>")
                    End If
                    ' --------------------------------------------------------

                    If intPOMode < 1 Then
                        ' ----- PO Details ---------------------------------------
                        If iLoop < 1 Then
                            strShowNoShowValue = "name='exHdrPOMoreDetails' id='exHdrPOMoreDetails' style='display: " & IIf(intExPOMoreDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                            ' Customer
                            strValue = IIf(blnShowCustomer, Trim(dtDtl.Rows(j).Item("Customer")), Trim(dtDtl.Rows(j).Item("CompanyName")))
                            If blnShowCustomer Then
                                strValue2 = Trim(dtDtl.Rows(j).Item("CustomerDepartment"))
                                If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" Then strValue2 &= IIf(Trim(strValue2) = "", "", " - ") & Trim(dtDtl.Rows(j).Item("BuyerDescr"))
                                If Trim(strValue2) <> "" Then strValue &= IIf(Trim(strValue) = "", "", " - ") & Trim(strValue2)
                            End If
                            Response.Write("<td " & strShowNoShowValue & " width='2%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write(strValue & "&nbsp;")
                            strValue = IIf(blnShowCustomer, Trim(dtDtl.Rows(j).Item("CustomerID")), Trim(dtDtl.Rows(j).Item("CompanyID")))
                            Response.Write("<input type='hidden' name='hdCustomer_" & j & "' id='hdCustomer_" & j & "' value='" & strValue & "' />")
                            Response.Write("</td>")

                            ' Vendor
                            strValue = IIf(blnShowVendor, Trim(dtDtl.Rows(j).Item("Vendor")), Trim(dtDtl.Rows(j).Item("CompanyName")))

                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write(strValue & "&nbsp;")
                            strValue = IIf(blnShowVendor, Trim(dtDtl.Rows(j).Item("VendorID")), Trim(dtDtl.Rows(j).Item("CompanyID")))
                            Response.Write("<input type='hidden' name='hdVendor_" & j & "' id='hdVendor_" & j & "' value='" & strValue & "' />")
                            Response.Write("</td>")

                            ' Season
                            strValue = Trim(dtDtl.Rows(j).Item("SeasonDescr"))
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2'>")
                            Response.Write(strValue & "&nbsp;</td>")
                        End If
                        ' --------------------------------------------------------

                        ' ----- Team Details -------------------------------------
                        If iLoop < 1 Then
                            strShowNoShowValue = "name='exHdrPOTeamDetails' id='exHdrPOTeamDetails' style='display: " & IIf(intExPOTeamDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                            ' Division
                            strValue = Trim(dtDtl.Rows(j).Item("TeamDescr")) : strValue2 = Trim(dtDtl.Rows(j).Item("Coordinator"))
                            If InStr(strValue, strValue2) < 1 Then strValue &= " (" & strValue2 & ")"
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write(strValue & "&nbsp;</td>")

                            ' Team MR
                            strValue = Trim(dtDtl.Rows(j).Item("MR"))
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2'>")
                            Response.Write(strValue & "&nbsp;</td>")
                        End If
                        ' --------------------------------------------------------

                        ' ----- Item Details -------------------------------------
                        ' Item Details
                        strShowNoShowValue = "name='exHdrPOItemDetails' id='exHdrPOItemDetails' style='display: " & IIf(intExPOItemDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                        ' Hot Status
                        Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='top' class='" & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                        If Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) <> "" Then
                            Response.Write("<img alt='Item Visibility' src='" & POFxn.GetPOItemVisibilityIcon(Val(dtItem.Rows(iLoop).Item("HotStatus"))) & "' />")
                        End If
                        Response.Write("</td>")

                        ' PO Item Status
                        Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='center' valign='top' class='" & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                        If Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) <> "" Then
                            strValue = FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(iLoop).Item("POItemHdrStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                            strValue2 = FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(iLoop).Item("POItemHdrStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                            Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' />")
                        End If
                        Response.Write("</td>")

                        ' Item Comments
                        strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COM" & Chr(34) & "," _
                            & Chr(34) & Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) & Chr(34) & "," _
                            & Chr(34) & "52" & Chr(34) & "," _
                            & Chr(34) & Trim(dtDtl.Rows(j).Item("IIPONo")) & " - " & FrontObject.removeZeros(dtItem.Rows(iLoop).Item("ItemNo"), 2) _
                                    & Chr(34) & "," _
                            & Chr(34) & "" & strCaptionBuyerPO & " No. - " & Replace(Trim(dtDtl.Rows(j).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                    & "" & strCaptionTempPONo & " - " & Trim(dtDtl.Rows(j).Item("IIPONo")) & "; " _
                                    & "PO ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "; " _
                                    & IIf(blnShowCustomer, "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "; ", "") _
                                    & IIf(blnShowVendor, "Vendor - " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & "; ", "") _
                                    & IIf(blnShowCustomer And blnShowVendor And Trim(dtDtl.Rows(j).Item("CompanyName")) <> "", "Company - " & Replace(Trim(dtDtl.Rows(j).Item("CompanyName")), "'", "&#39;") & "; ", "") _
                                    & "SKU - " & FrontObject.removeZeros(dtItem.Rows(iLoop).Item("ItemNo"), 2) & "; " _
                                    & "" & IIf(blnShowCustomer, "Customer", "Vendor") & " Item Description - " & Trim(Replace(Replace(Replace(Replace(dtItem.Rows(iLoop).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "")) _
                                    & IIf(blnShowCustomer, "Customer Ref. - " & Replace(Replace(Replace(Trim(dtItem.Rows(iLoop).Item("CustomerItemRef")), Chr(34), ""), "'", "&#039;"), "\", "") & "; ", "") _
                                    & IIf(blnShowVendor, "Vendor Ref. - " & Replace(Replace(Replace(Trim(dtItem.Rows(iLoop).Item("VendorItemRef")), "'", "&#039;"), "\", ""), Chr(34), ""), "") _
                                    & Chr(34) & ")"

                        intAllCommentCount = 0 : intUnreadCommentCount = 0
                        strValue1 = POFxn.GetCommentIcon("52", Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                        strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                        Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='" & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                        If Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) <> "" Then
                            Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                        End If
                        Response.Write("</td>")

                        ' Item Ref
                        strValue = IIf(blnShowCustomer, Trim(dtItem.Rows(iLoop).Item("CustomerItemRef")), Trim(dtItem.Rows(iLoop).Item("VendorItemRef")))
                        If Trim(strValue) = "" Then
                            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                strValue = Trim(dtItem.Rows(iLoop).Item("ItemNo"))
                            Else
                                strValue = FrontObject.removeZeros(dtItem.Rows(iLoop).Item("ItemNo"), 2)
                            End If
                        End If

                        Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                        Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>" & strValue & "</a>&nbsp;</td>")

                        ' Item Brief Descr
                        strValue = Trim(dtItem.Rows(iLoop).Item("ItemBriefDescr"))
                        Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                        Response.Write(strValue & "&nbsp;</td>")

                        ' Theme
                        strValue = Trim(dtItem.Rows(iLoop).Item("Theme"))
                        Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                        Response.Write(strValue & "&nbsp;</td>")

                        ' Item Description
                        strValue = Trim(dtItem.Rows(iLoop).Item("CustomerItemDescr"))
                        If Trim(strValue) = "" Then strValue = Trim(dtItem.Rows(iLoop).Item("ItemDescr"))
                        strValue2 = Trim(dtItem.Rows(iLoop).Item("ColorDescr"))
                        If Trim(strValue2) <> "" Then strValue &= " (" & strValue2 & ")"
                        Response.Write("<td " & strShowNoShowValue & " width='2%' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                        Response.Write(strValue & "&nbsp;</td>")

                        ' Order Qty
                        strValue = "" : If dtItem.Rows(iLoop).Item("Qty") > 0 Then strValue = Format(Val(dtItem.Rows(iLoop).Item("Qty")), "##,##0")
                        Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='right' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                        Response.Write(strValue & "&nbsp;</td>")

                        ' Latest Delivery Date
                        strValue = CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("LatestDelDt"), intDtFormat, True, False)
                        Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' align='left' valign='top' class='BorderRightSilver " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                        Response.Write(strValue & "&nbsp;</td>")
                        ' --------------------------------------------------------

                        ' ----- PO Verified ON -----------------------------------
                        If iLoop < 1 Then
                            strShowNoShowValue = "name='exHdrPOVerifiedDetails' id='exHdrPOVerifiedDetails' style='display: " & IIf(intExPOVerifiedDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            If bRowEdit Then
                                Response.Write("<input type='checkbox' id='chkPOVerifiedON_" & j & "' name='chkPOVerifiedON_" & j & "' value='1' onclick='javascript:POVerifiedON_OnClickCheckRow(" & j & ")' />")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtPOVerifiedON_" & j, "hdPOVerifiedON_" & j, CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("POVerifiedON")), , bRowEdit))
                            Response.Write("</td>")
                        End If
                        ' --------------------------------------------------------

                        ' ----- PI Details ---------------------------------------
                        If iLoop < 1 Then
                            strShowNoShowValue = "name='exHdrPIDetails' id='exHdrPIDetails' style='display: " & IIf(intExPIDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            If bRowEdit Then
                                Response.Write("<input type='checkbox' id='chkPIDetails_" & j & "' name='chkPIDetails_" & j & "' value='1' onclick='javascript:PIDetails_OnClickCheckRow(" & j & ")' />")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            '' PI Received ON
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtPIReceivedON_" & j, "hdPIReceivedON_" & j, CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("PIReceivedON")), , bRowEdit, False, 0, True, "PIReceivedON_OnChange(" & j & ")"))
                            Response.Write("</td>")

                            '' PI Date
                            bVal = Not IsDBNull(dtDtl.Rows(j).Item("PIReceivedON"))
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write("<span name='spnPIDate_" & j & "' id='spnPIDate_" & j & "' style='" & IIf(bVal, "", "visibility:hidden") & "' >")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtPIDate_" & j, "hdPIDate_" & j, CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("PIDate")), , bRowEdit))
                            Response.Write("</span>")
                            Response.Write("</td>")

                            '' PI No
                            bVal = Not IsDBNull(dtDtl.Rows(j).Item("PIReceivedON"))
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write("<span name='spnPINo_" & j & "' id='spnPINo_" & j & "' style='" & IIf(bVal, "", "visibility:hidden") & "' >")
                            Response.Write("<input type='text' name='txtPINo_" & j & "' id='txtPINo_" & j & "' value='" & Replace(Trim(dtDtl.Rows(j).Item("PINo")), "'", "&#039;") & "' " _
                                & " " & IIf(bRowEdit, "", " readOnly ") & " " _
                                & " class='InputBorder questext2' style='width:100px; height: 16px; background-color: transparent' />")
                            Response.Write("<input type='hidden' name='hdPINo_" & j & "' id='hdPINo_" & j & "' value='" & Replace(Trim(dtDtl.Rows(j).Item("PINo")), "'", "&#039;") & "' />")
                            Response.Write("<input type='hidden' name='hdPINo2_" & j & "' id='hdPINo2_" & j & "' value='" & Replace(Trim(dtDtl.Rows(j).Item("PINo")), "'", "&#039;") & "' />")
                            Response.Write("<input type='hidden' name='hdPIHdrID_" & j & "' id='hdPIHdrID_" & j & "' value='" & Trim(dtDtl.Rows(j).Item("PIHdrID")) & "' />")
                            Response.Write("</span>")
                            Response.Write("</td>")

                            '' PI Print
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            If Trim(dtDtl.Rows(j).Item("PIHdrID")) <> "" Then
                                Response.Write("<img style='cursor:pointer' " _
                                & "src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/Print.jpg' " _
                                & "onclick='javascript:jsCallMasterForm(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ", " & Chr(34) & Trim(strOptionID) & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("PIHdrID")) & Chr(34) & ", " & Chr(34) & "PI" & Chr(34) & ", " & Chr(34) & "PISheet_Entry" & Chr(34) & ")' />")
                            End If
                            Response.Write("</td>")

                            '' PI Modified ON
                            bVal = Not IsDBNull(dtDtl.Rows(j).Item("PIReceivedON"))
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write("<span name='spnPIModifiedON_" & j & "' id='spnPIModifiedON_" & j & "' style='" & IIf(bVal, "", "visibility:hidden") & "' >")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtPIModifiedON_" & j, "hdPIModifiedON_" & j, CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("PIModifiedON")), , bRowEdit))
                            Response.Write("</span>")
                            Response.Write("</td>")

                            '' PI Sent ON
                            bVal = Not IsDBNull(dtDtl.Rows(j).Item("PIReceivedON"))
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write("<span name='spnPISentON_" & j & "' id='spnPISentON_" & j & "' style='" & IIf(bVal, "", "visibility:hidden") & "' >")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtPISentON_" & j, "hdPISentON_" & j, CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("PISentON")), , bRowEdit))
                            Response.Write("</span>")
                            Response.Write("</td>")

                            ' Vendor's Bank
                            Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2'>")
                            Response.Write("<input type='text' name='txtPIVendorBank_" & j & "' id='txtPIVendorBank_" & j & "' value='" & Replace(Trim(dtDtl.Rows(j).Item("VendorBank")), "'", "&#039;") & "' " _
                                & " " & IIf(bRowEdit, "", " disabled ") & " " _
                                & " readonly class='InputNoBorder questext2' style='width:80%; height: 16px; background-color: transparent' />")
                            If bRowEdit Then
                                Response.Write("<img style='cursor: pointer' alt='Select Customer Bank' name='imgPIVendorBank_" & j & "' id='imgPIVendorBank_" & j & "' " & _
                                    " onclick='OpenBankHelpRow(" & Chr(34) & "PIVendorBank" & Chr(34) & ", " & j & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("VendorID")) & Chr(34) & ")' " & _
                                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                            End If
                            Response.Write("<input type='hidden' name='hdPIVendorBankID_" & j & "' id='hdPIVendorBankID_" & j & "' value = '" & Trim(dtDtl.Rows(j).Item("VendorBankID")) & "' />")
                            Response.Write("</td>")
                        End If
                        ' --------------------------------------------------------

                        ' ----- LC Details ---------------------------------------
                        If iLoop < 1 Then
                            strShowNoShowValue = "name='exHdrLCDetails' id='exHdrLCDetails' style='display: " & IIf(intExLCDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            If bRowEdit Then
                                Response.Write("<input type='checkbox' id='chkLCDetails_" & j & "' name='chkLCDetails_" & j & "' value='1' onclick='javascript:LCDetails_OnClickCheckRow(" & j & ")' />")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            ' LC Not Required
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write("<input type='checkbox' id='txtLCNotRequired_" & j & "' name='txtLCNotRequired_" & j & "' value='1' onclick='javascript:LCNotRequired_OnClick(" & j & ")' " _
                                & " " & IIf(Val(dtDtl.Rows(j).Item("LCNotRequired")) > 0, " checked ", "") & " " & IIf(bRowEdit, "", " disabled ") & " />")

                            Response.Write("</td>")

                            ' LC Expected ON
                            bVal = Val(dtDtl.Rows(j).Item("LCNotRequired")) < 1
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write("<span name='spnLCExpectedON_" & j & "' id='spnLCExpectedON_" & j & "' style='" & IIf(bVal, "", "visibility:hidden") & "' >")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtLCExpectedON_" & j, "hdLCExpectedON_" & j, CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("LCExpectedON")), , bRowEdit))
                            Response.Write("</td>")

                            ' LC Received ON
                            bVal = Val(dtDtl.Rows(j).Item("LCNotRequired")) < 1
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write("<span name='spnLCReceivedON_" & j & "' id='spnLCReceivedON_" & j & "' style='" & IIf(bVal, "", "visibility:hidden") & "' >")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtLCReceivedON_" & j, "hdLCReceivedON_" & j, CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("LCReceivedON")), , bRowEdit, False, 0, True, "LCReceivedON_OnChange(" & j & ")"))
                            Response.Write("</span>")
                            Response.Write("</td>")

                            ' LC No
                            bVal = Val(dtDtl.Rows(j).Item("LCNotRequired")) < 1 AndAlso Not IsDBNull(CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("LCReceivedON")))
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write("<span name='spnLCNo_" & j & "' id='spnLCNo_" & j & "' style='" & IIf(bVal, "", "visibility:hidden") & "' >")
                            Response.Write("<input type='text' name='txtLCNo_" & j & "' id='txtLCNo_" & j & "' value='" & Replace(Trim(dtDtl.Rows(j).Item("LCNo")), "'", "&#039;") & "' " _
                                & " " & IIf(bRowEdit, "", " readOnly ") & " " _
                                & " class='InputBorder questext2' style='width:96%; height: 16px; background-color: transparent' />")
                            Response.Write("</span>")
                            Response.Write("</td>")

                            ' LC Date
                            bVal = Val(dtDtl.Rows(j).Item("LCNotRequired")) < 1 AndAlso Not IsDBNull(CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("LCReceivedON")))
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write("<span name='spnLCDate_" & j & "' id='spnLCDate_" & j & "' style='" & IIf(bVal, "", "visibility:hidden") & "' >")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtLCDate_" & j, "hdLCDate_" & j, CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("LCDate")), , bRowEdit))
                            Response.Write("</span>")
                            Response.Write("</td>")

                            ' LC Expiry ON
                            bVal = Val(dtDtl.Rows(j).Item("LCNotRequired")) < 1 AndAlso Not IsDBNull(CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("LCReceivedON")))
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            Response.Write("<span name='spnLCExpiryON_" & j & "' id='spnLCExpiryON_" & j & "' style='" & IIf(bVal, "", "visibility:hidden") & "' >")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtLCExpiryON_" & j, "hdLCExpiryON_" & j, CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("LCExpiryON")), , bRowEdit))
                            Response.Write("</span>")
                            Response.Write("</td>")

                            ' Customer's Bank
                            Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2'>")
                            Response.Write("<input type='text' name='txtLCCustomerBank_" & j & "' id='txtLCCustomerBank_" & j & "' value='" & Replace(Trim(dtDtl.Rows(j).Item("CustomerBank")), "'", "&#039;") & "' " _
                                & " " & IIf(bRowEdit, "", " disabled ") & " " _
                                & " readonly class='InputNoBorder questext2' style='width:80%; height: 16px; background-color: transparent' />")
                            If bRowEdit Then
                                Response.Write("<img style='cursor: pointer' alt='Select Customer Bank' name='imgLCCustomerBank_" & j & "' id='imgLCCustomerBank_" & j & "' " & _
                                    " onclick='OpenBankHelpRow(" & Chr(34) & "LCCustomerBank" & Chr(34) & ", " & j & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("CustomerID")) & Chr(34) & ")' " & _
                                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                            End If
                            Response.Write("<input type='hidden' name='hdLCCustomerBankID_" & j & "' id='hdLCCustomerBankID_" & j & "' value = '" & Trim(dtDtl.Rows(j).Item("CustomerBankID")) & "' />")
                            Response.Write("</td>")
                        End If
                        ' --------------------------------------------------------

                        ' ----- Term Details -------------------------------------
                        If iLoop < 1 Then
                            strShowNoShowValue = "name='exHdrTermDetails' id='exHdrTermDetails' style='display: " & IIf(intExTermDetails = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                            Response.Write("<td " & strShowNoShowValue & " width='1%' rowspan='" & dtItem.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver questext2'>")
                            If bRowEdit Then
                                Response.Write("<input type='checkbox' id='chkTermDetails_" & j & "' name='chkTermDetails_" & j & "' value='1' onclick='javascript:TermDetails_OnClickCheckRow(" & j & ")' />")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            ' Price Term Details
                            Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2'>")
                            Response.Write("<input type='text' name='txtTermPrice_" & j & "' id='txtTermPrice_" & j & "' value='" & Replace(Trim(dtDtl.Rows(j).Item("PriceTerm")), "'", "&#039;") & "' " _
                                & " " & IIf(bRowEdit, "", " disabled ") & " " _
                                & " readonly class='InputNoBorder questext2' style='width:80%; height: 16px; background-color: transparent' />")
                            If bRowEdit Then
                                Response.Write("<img style='cursor: pointer' alt='Select Price Term' name='imgTermPrice_" & j & "' id='imgTermPrice_" & j & "' " & _
                                    " onclick='OpenHelpRow(" & Chr(34) & "7" & Chr(34) & ", " & Chr(34) & "TermPrice" & Chr(34) & ", " & j & ")' " & _
                                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                            End If
                            Response.Write("<input type='hidden' name='hdTermPriceID_" & j & "' id='hdTermPriceID_" & j & "' value = '" & Trim(dtDtl.Rows(j).Item("PriceTermID")) & "' />")
                            Response.Write("</td>")

                            ' Payment Term Details
                            Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2'>")
                            Response.Write("<input type='text' name='txtTermPayment_" & j & "' id='txtTermPayment_" & j & "' value='" & Replace(Trim(dtDtl.Rows(j).Item("PaymentTerm")), "'", "&#039;") & "' " _
                                & " " & IIf(bRowEdit, "", " disabled ") & " " _
                                & " readonly class='InputNoBorder questext2' style='width:80%; height: 16px; background-color: transparent' />")
                            If bRowEdit Then
                                Response.Write("<img style='cursor: pointer' alt='Select Payment Term' name='imgTermPayment_" & j & "' id='imgTermPayment_" & j & "' " & _
                                    " onclick='OpenHelpRow(" & Chr(34) & "224" & Chr(34) & ", " & Chr(34) & "TermPayment" & Chr(34) & ", " & j & ")' " & _
                                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                            End If
                            Response.Write("<input type='hidden' name='hdTermPaymentID_" & j & "' id='hdTermPaymentID_" & j & "' value = '" & Trim(dtDtl.Rows(j).Item("PaymentTermID")) & "' />")
                            Response.Write("</td>")

                            ' Shipment Term Details
                            Response.Write("<td " & strShowNoShowValue & " nowrap width='1%' rowspan='" & dtItem.Rows.Count & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2'>")
                            Response.Write("<input type='text' name='txtTermShipment_" & j & "' id='txtTermShipment_" & j & "' value='" & Replace(Trim(dtDtl.Rows(j).Item("ShipmentTerm")), "'", "&#039;") & "' " _
                                & " " & IIf(bRowEdit, "", " disabled ") & " " _
                                & " readonly class='InputNoBorder questext2' style='width:80%; height: 16px; background-color: transparent' />")
                            If bRowEdit Then
                                Response.Write("<img style='cursor: pointer' alt='Select Shipment Term' name='imgTermShipment_" & j & "' id='imgTermShipment_" & j & "' " & _
                                    " onclick='OpenHelpRow(" & Chr(34) & "220" & Chr(34) & ", " & Chr(34) & "TermShipment" & Chr(34) & ", " & j & ")' " & _
                                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                            End If
                            Response.Write("<input type='hidden' name='hdTermShipmentID_" & j & "' id='hdTermShipmentID_" & j & "' value = '" & Trim(dtDtl.Rows(j).Item("ShipmentTermID")) & "' />")
                            Response.Write("</td>")
                        End If
                    Else
                        If Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) <> Trim(strSetID) Then
                            intPOItemHdrCount = dtItem.Select("POItemHdrRowID='" & Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) & "'").Length
                            ' ----- Item Details -------------------------------------
                            ' Hot Status
                            Response.Write("<td nowrap width='1%' rowspan='" & intPOItemHdrCount & "' align='center' valign='top' class='" & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            If Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) <> "" Then
                                Response.Write("<img alt='Item Visibility' src='" & POFxn.GetPOItemVisibilityIcon(Val(dtItem.Rows(iLoop).Item("HotStatus"))) & "' />")
                            End If
                            Response.Write("</td>")

                            ' PO Item Status
                            Response.Write("<td nowrap width='1%' rowspan='" & intPOItemHdrCount & "' align='center' valign='top' class='" & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            If Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) <> "" Then
                                strValue = FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(iLoop).Item("POItemHdrStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                                strValue2 = FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(iLoop).Item("POItemHdrStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                                Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' />")
                            End If
                            Response.Write("</td>")

                            ' Item Comments
                            strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COM" & Chr(34) & "," _
                                & Chr(34) & Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) & Chr(34) & "," _
                                & Chr(34) & "52" & Chr(34) & "," _
                                & Chr(34) & Trim(dtDtl.Rows(j).Item("IIPONo")) & " - " & FrontObject.removeZeros(dtItem.Rows(iLoop).Item("ItemNo"), 2) _
                                        & Chr(34) & "," _
                                & Chr(34) & "" & strCaptionBuyerPO & " No. - " & Replace(Trim(dtDtl.Rows(j).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                        & "" & strCaptionTempPONo & " - " & Trim(dtDtl.Rows(j).Item("IIPONo")) & "; " _
                                        & "PO ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "; " _
                                        & IIf(blnShowCustomer, "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "; ", "") _
                                        & IIf(blnShowVendor, "Vendor - " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & "; ", "") _
                                        & IIf(blnShowCustomer And blnShowVendor And Trim(dtDtl.Rows(j).Item("CompanyName")) <> "", "Company - " & Replace(Trim(dtDtl.Rows(j).Item("CompanyName")), "'", "&#39;") & "; ", "") _
                                        & "SKU - " & FrontObject.removeZeros(dtItem.Rows(iLoop).Item("ItemNo"), 2) & "; " _
                                        & "" & IIf(blnShowCustomer, "Customer", "Vendor") & " Item Description - " & Trim(Replace(Replace(Replace(Replace(dtItem.Rows(iLoop).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "")) _
                                        & IIf(blnShowCustomer, "Customer Ref. - " & Replace(Replace(Replace(Trim(dtItem.Rows(iLoop).Item("CustomerItemRef")), Chr(34), ""), "'", "&#039;"), "\", "") & "; ", "") _
                                        & IIf(blnShowVendor, "Vendor Ref. - " & Replace(Replace(Replace(Trim(dtItem.Rows(iLoop).Item("VendorItemRef")), "'", "&#039;"), "\", ""), Chr(34), ""), "") _
                                        & Chr(34) & ")"

                            intAllCommentCount = 0 : intUnreadCommentCount = 0
                            strValue1 = POFxn.GetCommentIcon("52", Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                            strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                            Response.Write("<td rowspan='" & intPOItemHdrCount & "' align='left' valign='top' class='" & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            If Trim(dtItem.Rows(iLoop).Item("POItemHdrRowID")) <> "" Then
                                Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                            End If
                            Response.Write("</td>")

                            ' Item Ref
                            strValue = IIf(blnShowCustomer, Trim(dtItem.Rows(iLoop).Item("CustomerItemRef")), Trim(dtItem.Rows(iLoop).Item("VendorItemRef")))
                            If Trim(strValue) = "" Then
                                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                    strValue = Trim(dtItem.Rows(iLoop).Item("ItemNo"))
                                Else
                                    strValue = FrontObject.removeZeros(dtItem.Rows(iLoop).Item("ItemNo"), 2)
                                End If
                            End If

                            Response.Write("<td rowspan='" & intPOItemHdrCount & "' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>" & strValue & "</a>&nbsp;")
                            Response.Write("</td>")

                            ' Item Brief Descr
                            strValue = Trim(dtItem.Rows(iLoop).Item("ItemBriefDescr"))
                            Response.Write("<td rowspan='" & intPOItemHdrCount & "' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(strValue & "&nbsp;</td>")

                            ' Item Description
                            strValue = Trim(dtItem.Rows(iLoop).Item("CustomerItemDescr"))
                            If Trim(strValue) = "" Then strValue = Trim(dtItem.Rows(iLoop).Item("ItemDescr"))
                            strValue2 = Trim(dtItem.Rows(iLoop).Item("ColorDescr"))
                            If Trim(strValue2) <> "" Then strValue &= " (" & strValue2 & ")"
                            Response.Write("<td rowspan='" & intPOItemHdrCount & "' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(strValue & "&nbsp;</td>")

                            ' Order Qty
                            strValue = "" : If dtItem.Rows(iLoop).Item("Qty") > 0 Then strValue = Format(Val(dtItem.Rows(iLoop).Item("Qty")), "##,##0")
                            Response.Write("<td nowrap rowspan='" & intPOItemHdrCount & "' align='right' valign='top' class='BorderRightSilver " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(strValue & "&nbsp;</td>")
                        End If
                        ' --------------------------------------------------------

                        ' ------- Delivery Dates ----------------------------------
                        If intPOMode = 1 Then
                            blnCanEditDates = bRowEdit AndAlso Val(dtDtl.Rows(j).Item("Status")) <= 20 AndAlso Val(dtItem.Rows(iLoop).Item("POItemHdrStatus")) <= 20
                            strShowNoShowValue = "name ='exHdrDeliveryDates' id='exHdrDeliveryDates' style='display: " & IIf(intExShowDeliveryDates = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                            ' Select Dates
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & "' questext2>")
                            Response.Write("<input type='checkbox' id='chkDeliveryDates_" & iCount & "' name='chkDeliveryDates_" & iCount & "' value='1' " & IIf(blnCanEditDates, " onclick='javascript:DeliveryDates_OnClickCheckRow(" & iCount & ")' ", " disabled ") & " />")

                            Response.Write("<input type='hidden' id='hdPOReceiptDt_" & iCount & "' name='hdPOReceiptDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ReciptDate")) & "' />")
                            Response.Write("<input type='hidden' id='hdShipTermDays_" & iCount & "' name='hdShipTermDays_" & iCount & "' value='" & Format(dtItem.Rows(iLoop).Item("ShipTermDays"), "0") & "' />")
                            Response.Write("<input type='hidden' id='hdPaddingDays_" & iCount & "' name='hdPaddingDays_" & iCount & "' value='" & Format(dtItem.Rows(iLoop).Item("PaddingDays"), "0") & "' />")
                            Response.Write("</td>")

                            ' Delivery Date
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtDeliveryDt_" & iCount, "hdDeliveryDt_" & iCount, CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("DeliveryDt")), , blnCanEditDates, True, , , "DeliveryDate_OnChange(" & iCount & ")"))
                            Response.Write("<input type='hidden' id='hdDeliveryDt2_" & iCount & "' name='hdDeliveryDt2_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("DeliveryDt")) & "' />")
                            Response.Write("</td>")

                            ' Confirm Delivery Date
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtConfirmDelDt_" & iCount, "hdConfirmDelDt_" & iCount, CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ConfirmDelDt")), , blnCanEditDates And IsDBNull(dtItem.Rows(iLoop).Item("ExtendedDt")), True, , , "ConfirmDelDt_OnChange(" & iCount & ")"))
                            Response.Write("<input type='hidden' id='hdConfirmDelDt2_" & iCount & "' name='hdConfirmDelDt2_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ConfirmDelDt")) & "' />")
                            Response.Write("</td>")

                            ' Shipment Target Date
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtShipTargetDt_" & iCount, "hdShipTargetDt_" & iCount, CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ShipTargetDt")), , blnCanEditDates, True, , , "ShipTargetDt_OnChange(" & iCount & ")"))
                            Response.Write("<input type='hidden' id='hdShipTargetDt2_" & iCount & "' name='hdShipTargetDt2_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ShipTargetDt")) & "' />")
                            Response.Write("</td>")

                            ' Ex-Factory Date
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtExFactory_" & iCount, "hdExFactory_" & iCount, CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ExFactory")), , blnCanEditDates AndAlso IsDBNull(dtItem.Rows(iLoop).Item("ExtendedDt"))))
                            Response.Write("<input type='hidden' id='hdExFactory2_" & iCount & "' name='hdExFactory2_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ExFactory")) & "' />")
                            Response.Write("</td>")

                            ' TnA End Date
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtMaxTnAEndDt_" & iCount, "hdMaxTnAEndDt_" & iCount, CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("MaxTnAEndDt")), , False))
                            Response.Write("</td>")

                            ' ETD Date
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtETDDate_" & iCount, "hdETDDate_" & iCount, CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ETD")), , blnCanEditDates, True, , , "POETDDate_OnChange(" & iCount & ")"))
                            Response.Write("<input type='hidden' id='hdETDDate2_" & iCount & "' name='hdETDDate2_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ETD")) & "' />")
                            Response.Write("</td>")

                            ' In-DC Date
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtInDCDate_" & iCount, "hdInDCDate_" & iCount, CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("InDCDate")), , blnCanEditDates))
                            Response.Write("<input type='hidden' id='hdInDCDate2_" & iCount & "' name='hdInDCDate2_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("InDCDate")) & "' />")
                            Response.Write("</td>")

                            ' In-Store Date
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' valign='top' class='BorderRightSilver " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtInStoreDate_" & iCount, "hdInStoreDate_" & iCount, CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("InStoreDate")), , blnCanEditDates))
                            Response.Write("<input type='hidden' id='hdInStoreDate2_" & iCount & "' name='hdInStoreDate2_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("InStoreDate")) & "' />")
                            Response.Write("</td>")
                            ' --------------------------------------------------------

                            ' ------- Extensions -------------------------------------
                            strShowNoShowValue = "name='exHdrExtensions' id='exHdrExtensions' style='display: " & IIf(intExShowExtensions = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                            blnCanEditExtend = (blnExtendMulti OrElse (IsDBNull(dtItem.Rows(iLoop).Item("ExtendedDt")) AndAlso blnExtend)) _
                                   AndAlso Val(dtDtl.Rows(j).Item("Status")) <= 20 AndAlso Val(dtItem.Rows(iLoop).Item("POItemHdrStatus")) <= 20 _
                                   AndAlso Not IsDBNull(dtItem.Rows(iLoop).Item("ConfirmDelDt")) _
                                   AndAlso Not IsDBNull(dtItem.Rows(iLoop).Item("MaxTnAEndDt"))

                            ' Select Extension
                            Response.Write("<td " & strShowNoShowValue & " width='2%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<input type='checkbox' id='chkExtensions_" & iCount & "' name='chkExtensions_" & iCount & "' value='1' " & IIf(blnCanEditExtend, "onclick='javascript:Extensions_OnClickCheckRow(" & iCount & ")'", " disabled ") & " />")
                            Response.Write("<input type='hidden' name='hdLatestDelDt_" & iCount & "' id='hdLatestDelDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("LatestDelDt")) & "' />")
                            Response.Write("<input type='hidden' name='hdMaxExtendedDt_" & iCount & "' id='hdMaxExtendedDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(IIf(Not IsDBNull(dtItem.Rows(iLoop).Item("MaxExtendedDt")) AndAlso dtItem.Rows(iLoop).Item("MaxExtendedDt") > dtItem.Rows(iLoop).Item("LatestDelDt"), dtItem.Rows(iLoop).Item("MaxExtendedDt"), dtItem.Rows(iLoop).Item("LatestDelDt"))) & "' />")
                            Response.Write("</td>")

                            ' Extentions Taken
                            Response.Write("<td " & strShowNoShowValue & " width='2%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            If Val(dtItem.Rows(iLoop).Item("NoOfExtension")) > 0 Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "EXDLY" & Chr(34) & "," & Chr(34) & dtItem.Rows(iLoop).Item("POItemHdrRowID") & Chr(34) & "," & Chr(34) & IIf(intPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")' class='questext2'>")
                            Response.Write("" & IIf(Val(dtItem.Rows(iLoop).Item("NoOfExtension")) > 0, FrontObject.ConvertInt2String(dtItem.Rows(iLoop).Item("NoOfExtension")), "&nbsp;") & "")
                            Response.Write("</a></td>")

                            ' Extended Delivery Date
                            Response.Write("<td " & strShowNoShowValue & " width='2%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtExtendedDt_" & iCount, "hdExtendedDt_" & iCount, CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ExtendedDt")), , blnCanEditExtend, True, , , "ExtendedDt_OnChange(" & iCount & ")"))
                            Response.Write("<input type='hidden' id='hdExtendedDt2_" & iCount & "' name='hdExtendedDt2_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ExtendedDt")) & "' />")
                            Response.Write("</td>")

                            ' Extended Ex-Factory Date
                            Response.Write("<td " & strShowNoShowValue & " width='2%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtExExFactoryDt_" & iCount, "hdExExFactoryDt_" & iCount, CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ExFactory")), , blnCanEditExtend, True, , , "ExExFactory_OnChange(" & iCount & ")"))
                            Response.Write("<input type='hidden' id='hdExExFactoryDt2_" & iCount & "' name='hdExExFactoryDt2_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ExFactory")) & "' />")
                            Response.Write("</td>")

                            ' Reason
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRightSilver " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<input type='text' name='txtExReason_" & iCount & "' id='txtExReason_" & iCount & "' value='' " _
                                & " " & IIf(blnCanEditExtend, "", " readOnly ") & " class='InputBorder questext2' style='width:96%; height: 16px; background-color: transparent' />")
                            Response.Write("&nbsp;</td>")
                            ' --------------------------------------------------------

                            ' ------- Commission -------------------------------------
                            If blnCommission Then
                                strShowNoShowValue = "name='exCommission' id='exCommission' style='display: " & IIf(intExShowCommission = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                                ' Select Commission
                                Response.Write("<td " & strShowNoShowValue & " width='2%' align='center' nowrap valign='top' class='BorderRightSilver " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                                Response.Write("<input type='checkbox' id='chkCommission_" & iCount & "' name='chkCommission_" & iCount & "' value='1' " & IIf(blnEdit, "onclick='javascript:Commission_OnClickCheckRow(" & iCount & ")'", " disabled ") & " />")
                                Response.Write("<input type='hidden' name='hdCommCustomerID_" & iCount & "' id='hdCommCustomerID_" & iCount & "' value='" & Trim(dtItem.Rows(iLoop).Item("CustomerID")) & "' />")
                                Response.Write("<input type='hidden' name='hdCommVendorID_" & iCount & "' id='hdCommVendorID_" & iCount & "' value='" & Trim(dtItem.Rows(iLoop).Item("VendorID")) & "' />")
                                Response.Write("<input type='hidden' name='hdCommDeptID_" & iCount & "' id='hdCommDeptID_" & iCount & "' value='" & Trim(dtItem.Rows(iLoop).Item("DeptID")) & "' />")
                                ' Response.Write("<input type='hidden' name='hdCommProductID_" & iCount "' id='hdCommProductID_" & j & "_" & intLoop & "' value='" & IIf(Trim(dtItem.Rows(intLoop).Item("ProductID")) <> "", Trim(dtItem.Rows(intLoop).Item("ProductID")), Trim(dtDtl.Rows(j).Item("ProductID"))) & "' />")
                                Response.Write("<input type='hidden' name='hdCommProductID_" & iCount & "' id='hdCommProductID_" & iCount & "' value='" & Trim(dtItem.Rows(iLoop).Item("ProductID")) & "' />")
                                Response.Write("</td>")

                                ' Customer Commission
                                Dim sCboCusCom As String
                                Dim cboCount As Integer
                                sCboCusCom = FrontObject.BuildHTMLCombo("%~0|Amt~1", "CboCAmtType_" & iCount, dtItem.Rows(iLoop).Item("CustomerComAmtType"), "SetCommType(this.id," & Chr(34) & "txtCommissionCustomerPage_" & iCount & Chr(34) & ")", cboCount, , "45px")

                                bVal = blnMultiCustomer
                                Response.Write("<td " & strShowNoShowValue & "  align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                                Response.Write("<input type='hidden' id='hdCboCAmtType_" & iCount & "' name='hdCboCAmtType_" & iCount & "' value='" & Val(dtItem.Rows(iLoop).Item("CustomerComAmtType")) & "'/>")
                                Response.Write("<input type='text' name='txtCommissionCustomerPage_" & iCount & "' id='txtCommissionCustomerPage_" & iCount & "' " & _
                                    " " & IIf(blnEdit, "onblur='validateCommission(" & iCount & "," & Chr(34) & "CboCAmtType_" & Chr(34) & ",this)'", " disabled ") & " value='" & Format(dtItem.Rows(iLoop).Item("CommissionCustomerPage"), "0.00") & "' " & _
                                    " class='InputBorder questext2' style='width:70px; height: 16px; background-color: transparent' />&nbsp;" & _
                                              IIf(blnChangeCommType, sCboCusCom, "<span id='CommCType' name='CommCType'>" & IIf(Val(dtItem.Rows(iLoop).Item("CustomerComAmtType")) > 0, "Amt", "%") & "</span>") & "")
                                Response.Write("&nbsp;</td>")

                                ' Vendor Commission
                                Dim sCboVenCom As String
                                sCboVenCom = FrontObject.BuildHTMLCombo("%~0|Amt~1", "CboVAmtType_" & iCount, dtItem.Rows(iLoop).Item("VendorComAmtType"), "SetCommType(this.id," & Chr(34) & "txtCommissionVendorPage_" & iCount & Chr(34) & ")", cboCount, , "45px")

                                bVal = blnMultiVendor
                                Response.Write("<td " & strShowNoShowValue & "  align='center' nowrap valign='top' class='BorderRightSilver " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                                Response.Write("<input type='hidden' id='hdCboVAmtType_" & iCount & "' name='hdCboVAmtType_" & iCount & "' value='" & Val(dtItem.Rows(iLoop).Item("VendorComAmtType")) & "'/>")
                                Response.Write("<input type='text' name='txtCommissionVendorPage_" & iCount & "' id='txtCommissionVendorPage_" & iCount & "' " & _
                                    " " & IIf(blnEdit, "onblur='validateCommission(" & iCount & "," & Chr(34) & "CboVAmtType_" & Chr(34) & ",this)'", " disabled ") & " value='" & Format(dtItem.Rows(iLoop).Item("CommissionVendorPage"), "0.00") & "' " & _
                                    " class='InputBorder questext2' style='width:70px; height: 16px; background-color: transparent' />&nbsp;" & _
                                    IIf(blnChangeCommType, sCboVenCom, "<span id='VenCType' name='VenCType'>" & IIf(Val(dtItem.Rows(iLoop).Item("VendorComAmtType")) > 0, "Amt", "%") & "</span>") & "")
                                Response.Write("&nbsp;</td>")
                            End If
                            ' --------------------------------------------------------

                            ' ------- Voyage -----------------------------------------
                            blnCanEditVoyage = bRowEdit AndAlso Val(dtDtl.Rows(j).Item("Status")) <= 20 AndAlso Val(dtItem.Rows(iLoop).Item("POItemHdrStatus")) <= 20
                            strShowNoShowValue = "name='exHdrVoyage' id='exHdrVoyage' style='display: " & IIf(intExShowVoyage = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                            ' Select Voyage
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<input type='checkbox' id='chkVoyage_" & iCount & "' name='chkVoyage_" & iCount & "' value='1' " & IIf(blnCanEditVoyage, "onclick='javascript:Voyage_OnClickCheckRow(" & iCount & ")'", " disabled ") & " />")
                            Response.Write("</td>")

                            ' Ship Via
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<input type='text' name='txtShipVia_" & iCount & "' id='txtShipVia_" & iCount & "' value='" & Replace(Trim(dtItem.Rows(iLoop).Item("ShipMode")), "'", "&#039;") & "' " _
                                 & " " & IIf(blnCanEditVoyage, "", " disabled ") & " " _
                                 & " readonly class='InputNoBorder questext2' style='width:75%; height: 16px; background-color: transparent' />")
                            If blnCanEditVoyage Then
                                Response.Write("<img style='cursor: pointer' alt='Select Port of Loading' name='imgShipVia_" & iCount & "' id='imgShipVia_" & iCount & "' " & _
                                    " onclick='jsOpenHelp(" & Chr(34) & "225" & Chr(34) & ", " & Chr(34) & "txtShipVia_" & iCount & Chr(34) & ", " & Chr(34) & "hdShipViaID_" & iCount & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " & _
                                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                            End If
                            Response.Write("<input type='hidden' name='hdShipViaID_" & iCount & "' id='hdShipViaID_" & iCount & "' value = '" & Trim(dtItem.Rows(iLoop).Item("ShipModeID")) & "' />")
                            Response.Write("&nbsp;</td>")

                            ' Port of Loading
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<input type='text' name='txtPortOfLoad_" & iCount & "' id='txtPortOfLoad_" & iCount & "' value='" & Replace(Trim(dtItem.Rows(iLoop).Item("PortofLoading")), "'", "&#039;") & "' " _
                                    & " " & IIf(blnCanEditVoyage, "", " disabled ") & " " _
                                    & " readonly class='InputNoBorder questext2' style='width:78%; height: 16px; background-color: transparent' />")
                            If blnCanEditVoyage Then
                                Response.Write("<img style='cursor: pointer' alt='Select Port of Loading' name='imgPortOfLoad_" & iCount & "' id='imgPortOfLoad_" & iCount & "' " & _
                                    " onclick='jsOpenHelp(" & Chr(34) & "240" & Chr(34) & ", " & Chr(34) & "txtPortOfLoad_" & iCount & Chr(34) & ", " & Chr(34) & "hdPortOfLoadID_" & iCount & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " & _
                                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                            End If
                            Response.Write("<input type='hidden' name='hdPortOfLoadID_" & iCount & "' id='hdPortOfLoadID_" & iCount & "' value = '" & Trim(dtItem.Rows(iLoop).Item("PortofLoadingID")) & "' />")
                            Response.Write("&nbsp;</td>")

                            ' Port of Discharge
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<input type='text' name='txtPortOfDischarge_" & iCount & "' id='txtPortOfDischarge_" & iCount & "' value='" & Replace(Trim(dtItem.Rows(iLoop).Item("PortOfDischarge")), "'", "&#039;") & "' " _
                                & " " & IIf(blnCanEditVoyage, "", " disabled ") & " " _
                                & " readonly class='InputNoBorder questext2' style='width:78%; height: 16px; background-color: transparent' />")
                            If blnCanEditVoyage Then
                                Response.Write("<img style='cursor: pointer' alt='Select Port of Discharge' name='imgPortOfDischarge_" & iCount & "' id='imgPortOfDischarge_" & iCount & "' " & _
                                    " onclick='jsOpenHelp(" & Chr(34) & "240" & Chr(34) & ", " & Chr(34) & "txtPortOfDischarge_" & iCount & Chr(34) & ", " & Chr(34) & "hdPortOfDischargeID_" & iCount & Chr(34) & ", " & Chr(34) & "btnPortOfDischarge_" & iCount & Chr(34) & ")' " & _
                                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                                Response.Write("<input type='button' name='btnPortOfDischarge_" & iCount & "' id='btnPortOfDischarge_" & iCount & "' style='width:0px;height:0px;visibility:hidden' onclick='javascript:Voyage_OnChangePortOfDischarge(" & iCount & ")' />")
                            End If
                            Response.Write("<input type='hidden' name='hdPortOfDischargeID_" & iCount & "' id='hdPortOfDischargeID_" & iCount & "' value = '" & Trim(dtItem.Rows(iLoop).Item("PortOfDischargeID")) & "' />")
                            Response.Write("<input type='hidden' name='hdPortOfDischargeID2_" & iCount & "' id='hdPortOfDischargeID2_" & iCount & "' value = '" & Trim(dtItem.Rows(iLoop).Item("PortOfDischargeID")) & "' />")
                            Response.Write("&nbsp;</td>")

                            ' Final Destination
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRightSilver " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<input type='text' name='txtDestination_" & iCount & "' id='txtDestination_" & iCount & "' value='" & Replace(Trim(dtItem.Rows(iLoop).Item("Destination")), "'", "&#039;") & "' " _
                                & " " & IIf(blnCanEditVoyage, "", " readOnly ") & " " _
                                & " class='InputBorder questext2' style='width:96%; height: 16px; background-color: transparent' />")
                            Response.Write("&nbsp;</td>")
                            ' --------------------------------------------------------

                            ' ------- Item Header -----------------------------------------
                            blnCanEditItemHeader = bRowEdit AndAlso Val(dtDtl.Rows(j).Item("Status")) <= 20 AndAlso Val(dtItem.Rows(iLoop).Item("POItemHdrStatus")) <= 20
                            strShowNoShowValue = "name='exHdrItemHeader' id='exHdrItemHeader' style='display: " & IIf(intExShowItemHeader = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                            ' Select
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<input type='checkbox' id='chkItemHeader_" & iCount & "' name='chkItemHeader_" & iCount & "' value='1' " & IIf(blnCanEditItemHeader, "onclick='javascript:ItemHeader_OnClickCheckRow(" & iCount & ")'", " disabled ") & " />")
                            Response.Write("</td>")

                            ' Item Repeat Status
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<select name='cboItemRepeat_" & iCount & "' id='cboItemRepeat_" & iCount & "' valign='Top' disabled style='font-size: x-small; height: 22px; visibility: visible;'>")
                            Response.Write("	<option " & IIf(Val(dtItem.Rows(iLoop).Item("ItemRepeat")) = -1, "selected", "") & " value=-1>[Not Selected]</option>")
                            Response.Write("	<option " & IIf(Val(dtItem.Rows(iLoop).Item("ItemRepeat")) = 0, "selected", "") & " value=0>New Item</option>")
                            Response.Write("	<option " & IIf(Val(dtItem.Rows(iLoop).Item("ItemRepeat")) > 0, "selected", "") & " value=1>Repeat Item</option>")
                            Response.Write("</select>")
                            Response.Write("<input type='hidden' name='hdItemRepeat_" & iCount & "' id='hdItemRepeat_" & iCount & "' value = " & Val(dtItem.Rows(iLoop).Item("ItemRepeat")) & " />")
                            Response.Write("&nbsp;</td>")
                            ' --------------------------------------------------------
                        ElseIf intPOMode = 10 Then
                            ' ------ Build TnA Status ---------------------------------------------------
                            intTnAStatus = 0 : strTnAMsg = "" : strToolTip = ""
                            strTnAMsg = Trim(dtItem.Rows(iLoop).Item("POTnAMessage"))
                            If Trim(strTnAMsg) <> "" Then
                                intTnAStatus = -1
                            ElseIf dtItem.Rows(iLoop).Item("TnAActualDone") > 0 Or dtItem.Rows(iLoop).Item("TnAHasComments") > 0 Or dtItem.Rows(iLoop).Item("TnAHasEnclosures") > 0 _
                                    Or dtItem.Rows(iLoop).Item("TnAHasTests") > 0 Or dtItem.Rows(iLoop).Item("QRPlanned") > 0 _
                                    Or dtItem.Rows(iLoop).Item("TnAHasSubActLog") > 0 Or dtItem.Rows(iLoop).Item("TnAHasCheckList") > 0 _
                                    Or dtItem.Rows(iLoop).Item("TnAHaveProdLog") > 0 Then
                                If dtItem.Rows(iLoop).Item("TnAActualDone") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "actual date(s)"
                                If dtItem.Rows(iLoop).Item("TnAHasComments") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "comments"
                                If dtItem.Rows(iLoop).Item("TnAHasEnclosures") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "enclosures"
                                If dtItem.Rows(iLoop).Item("TnAHasTests") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "test reports"
                                If dtItem.Rows(iLoop).Item("QRPlanned") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "inspections planned"
                                If dtItem.Rows(iLoop).Item("TnAHasSubActLog") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "sub-activites"
                                If dtItem.Rows(iLoop).Item("TnAHasCheckList") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "check-list"
                                If dtItem.Rows(iLoop).Item("TnAHaveProdLog") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "production log"
                                strTnAMsg = "TnA has " & strTnAMsg
                                intTnAStatus = 1
                            End If

                            blnIsTnAOwner = dtDtl.Rows(j).Item("IsTnAOwner") > 0 _
                                AndAlso Val(dtDtl.Rows(j).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0) _
                                AndAlso Val(dtItem.Rows(iLoop).Item("POItemHdrStatus")) = 0
                            blnCanTnA = blnCanPlanTnA AndAlso blnIsTnAOwner AndAlso intTnAStatus = 0
                            If blnCanTnA AndAlso (Val(dtDtl.Rows(j).Item("Status")) = 20 OrElse Val(dtItem.Rows(iLoop).Item("POItemHdrStatus")) = 20) Then
                                blnCanTnA = Not IsDBNull(dtItem.Rows(iLoop).Item("EndDt"))
                            End If
                            blnCanReviseTnA = blnCanPlanTnA AndAlso blnIsTnAOwner AndAlso intTnAStatus > 0
                            blnCanAddActivity = blnCanPlanTnA AndAlso blnIsTnAOwner _
                                AndAlso intTnAStatus >= 0 AndAlso Not IsDBNull(dtItem.Rows(iLoop).Item("EndDt"))

                            If blnCanTnA Then intTnAUpCount += 1
                            If blnCanReviseTnA Then intReviseTnAUpCount += 1
                            If blnCanAddActivity Then intAddActivityUpCount += 1
                            ' ---------------------------------------------------------------------------

                            strToolTip = ""
                            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                If Trim(dtItem.Rows(iLoop).Item("ProdRoute")) <> "" Then
                                    strToolTip &= strTnAMsg & IIf(Trim(strTnAMsg) = "", "", "<br />") & "Production Route: <b>" & Trim(Replace(dtItem.Rows(iLoop).Item("ProdRoute"), "'", "&#39;")) & "</b>"
                                End If
                                strToolTip = "title='header=[" & FrontObject.removeZeros(dtItem.Rows(iLoop).Item("DtlItemNo"), 2) & IIf(intTnAStatus < 0, " - MISSING", IIf(intTnAStatus > 0, " - WORK HAS STARTED", "")) & "] " _
                                    & "body=[" & strToolTip & "]'"
                            End If
                            strShowNoShowValue = "name='exHdrPOTnA' id='exHdrPOTnA' style='display: " & IIf(intExShowPOTnA = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                            ' Item Ref
                            strValue = FrontObject.removeZeros(dtItem.Rows(iLoop).Item("DtlItemNo"), 2) & IIf(Trim(dtItem.Rows(iLoop).Item("DtlColorDescr")) = "", "", " (" & Trim(dtItem.Rows(iLoop).Item("DtlColorDescr")) & ")")
                            Response.Write("<td " & strShowNoShowValue & " " & strToolTip & " align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>" & strValue & "</a>&nbsp;")
                            Response.Write("</td>")

                            ' Item Description
                            Response.Write("<td " & strShowNoShowValue & " " & strToolTip & "  align='left' valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("" & Trim(dtItem.Rows(iLoop).Item("DtlItemDescr")) & "")
                            Response.Write("</td>")

                            ' Select TnA
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<input type='checkbox' id='chkPOItemDtlTnA_" & iCount & "' name='chkPOItemDtlTnA_" & iCount & "' value='1' " & IIf(blnCanTnA, "", " disabled ") & " />")
                            If Trim(strTnAMsg) <> "" Then Response.Write("<br/><span class='ErrorMessage XXSmall'>" & Trim(strTnAMsg) & "</span>")
                            Response.Write("</td>")

                            ' Select Add Activity in TnA
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<input type='checkbox' id='chkPOItemDtlActivity_" & iCount & "' name='chkPOItemDtlActivity_" & iCount & "' value='1' " & IIf(blnCanAddActivity, "", " disabled ") & " />")
                            Response.Write("</td>")

                            ' Select Revise TnA
                            Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' nowrap valign='top' class='BorderRight " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            Response.Write("<input type='checkbox' id='chkPOItemDtlReviseTnA_" & iCount & "' name='chkPOItemDtlReviseTnA_" & iCount & "' value='1' " & IIf(blnCanReviseTnA, "", " disabled ") & " />")
                            Response.Write("<input type='hidden' id='hdCurrentEndDt_" & iCount & "' name='hdCurrentEndDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("EndDt")) & "' />")
                            Response.Write("<input type='hidden' id='hdTnALatestDelDt_" & iCount & "' name='hdTnALatestDelDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("LatestDelDt")) & "' />")
                            Response.Write("<input type='hidden' id='hdTnAPOETDDt_" & iCount & "' name='hdTnAPOETDDt_" & iCount & "' value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("ETD")) & "' />")
                            Response.Write("</td>")

                            ' TnA End Date
                            Response.Write("<td " & strShowNoShowValue & " " & strToolTip & " width='1%' align='center' nowrap valign='top' class='BorderRightSilver " & IIf(iLoop > 0, "BorderTop", "BorderTopSilver") & " questext2'>")
                            strValue = ""
                            If Not IsDBNull(dtItem.Rows(iLoop).Item("EndDt")) Then
                                strValue = "onclick='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & "," & Chr(34) & dtItem.Rows(iLoop).Item("POItemDtlRowID") & Chr(34) & "," & Chr(34) & IIf(intPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")' "
                            End If
                            Response.Write("<input type='text' name='txtCurrentEndDt_" & iCount & "' id='txtCurrentEndDt_" & iCount & "' readonly value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("EndDt")) & "' class='InputNoBorder " & IIf(Trim(strValue) <> "", "questions", "questext2") & "' style='Width:75px; " & IIf(Trim(strValue) <> "", "cursor: pointer;", "") & " ' " & strValue & " />")
                            Response.Write("</td>")
                        End If
                        strSetID = dtItem.Rows(iLoop).Item("POItemHdrRowID")
                    End If
                    iCount += 1
                    Response.Write("</tr>")
                Next
            Next

            btnUpTnA.Visible = (intPOMode = 10 AndAlso intTnAUpCount > 0)
            btnUpReviseTnA.Visible = (intPOMode = 10 AndAlso intReviseTnAUpCount > 0)
            btnUpAddActivity.Visible = (intPOMode = 10 AndAlso intAddActivityUpCount > 0)
            ' --------------------------Footer------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='" & (iTotalCount - IIf(intPOMode = 10, 4, 0)) & "' align='right' class='BorderTopSilver questext2'>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & IIf(intPOMode < 1, j, iCount) & "' />")
            Response.Write("</td>")

            If intPOMode = 10 Then
                Response.Write("<td name='exHdrPOTnA' id='exHdrPOTnA' style='display: " & IIf(intExShowPOTnA = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' align='right' class='BorderTopSilver questext2'>&nbsp;")
                If btnUpTnA.Visible Then
                    Response.Write("<input type='button' id='btnUpTnAJS' name='btnUpTnAJS' value='Generate...' class='InputButtonBorder XXSmall' onclick='javascript:SelectTnADates()' />")
                    ' Response.Write("<input type='button' id='btnSaveTnA_OnSelected' name='btnSaveTnA_OnSelected' onclick='SaveTnA_OnSelected()' style='display:none' />")
                    Response.Write("<input type='hidden' id='hdSaveTnA' name='hdSaveTnA' value='' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                Response.Write("<td name='exHdrPOTnA' id='exHdrPOTnA' style='display: " & IIf(intExShowPOTnA = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' align='left' class='BorderTopSilver questext2'>&nbsp;")
                If btnUpAddActivity.Visible Then
                    Response.Write("<input type='button' name='btnUpAddActivityJS' id='btnUpAddActivityJS' value='Add...' class='InputButtonBorder XXSmall' onclick='javascript:SelectActivity()' />")
                    Response.Write("<input type='button' id='btnAddActivity_OnSelected' name='btnAddActivity_OnSelected' onclick='SelectedAnActivity()' style='display:none' />")
                    Response.Write("<input type='hidden' id='hdActivityDetails' name='hdActivityDetails' value='' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                Response.Write("<td colspan='2' name='exHdrPOTnA' id='exHdrPOTnA' align='left'  style='display: " & IIf(intExShowPOTnA = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' class='BorderTopSilver questext2' >")
                If btnUpReviseTnA.Visible Then
                    Response.Write("<input type='button' name='btnUpReviseTnAJS' id='btnUpReviseTnAJS' value='Revise...' class='InputButtonBorder XXSmall' onclick='javascript:SelectReviseTnA()' />")
                    Response.Write("<input type='button' id='btnSaveRevisedTnA_OnSelected' name='btnSaveRevisedTnA_OnSelected' onclick='SaveRevisedTnA_OnSelected()' style='display:none' />")
                    Response.Write("<input type='hidden' id='hdRevisedTnAEndDt' name='hdRevisedTnAEndDt' value='' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            Response.Write("</table>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------------- Show Update Button --------------------------------------------
            Response.Write("<script type='text/javascript' language='javascript'>")
            Response.Write("SetAttributeByID('btnUpdate','','display','" & IIf(iCanEdit > 0 AndAlso intPOMode < 10, "", "none") & "');")
            Response.Write("POLogisticDetails_setVars('" & strOptionID & "', " & intPOMode & ", " & _
                " " & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~53")) & ", " & _
                " " & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~31~53")) & ", " & _
                " '" & Trim(strCustomerIDs) & "','" & Trim(strVendorIDs) & "'); ")
            Response.Write("</script>")
            ' ------------------------------------------------------------------------------------------
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            If Trim(Request("hdBulkActionParameter")) = "" Then Return
            If intPOMode < 1 Then
                SaveLogisticDate()
            ElseIf intPOMode = 1 Then
                SaveDeliveryDate()
            End If
        End Sub

        Private Sub SaveDeliveryDate()
            Dim arrItemDtl(), arrOneItemDtl(), strQry, strQry1, strNewID, strErrorMsg As String
            Dim i, iError, intError As Integer
            Dim blnDirty As Boolean
            Dim dtModLog, dtPOItemHdr As DataTable

            intError = 0
            arrItemDtl = Split(Trim(Request("hdBulkActionParameter")), "|~!")
            If IsNothing(arrItemDtl) Then Return

            For i = 0 To arrItemDtl.Length - 1
                If arrItemDtl(i) = "" Then Continue For
                arrOneItemDtl = Split(arrItemDtl(i), "!~|")
                If arrOneItemDtl.Length < 60 Then ReDim Preserve arrOneItemDtl(59)
                If Trim(arrOneItemDtl(2)) = "" OrElse (Val(arrOneItemDtl(10)) < 1 AndAlso Val(arrOneItemDtl(20)) < 1 AndAlso Val(arrOneItemDtl(30)) < 1 AndAlso Val(arrOneItemDtl(40)) < 1 AndAlso Val(arrOneItemDtl(50)) < 1) Then Continue For
                blnDirty = False : strErrorMsg = "" : iError = 0


                strQry = ""
                ' ---- Delivery Date -------------------------------------------------
                If Val(arrOneItemDtl(10)) > 0 Then
                    ' ---- Create Mod Log ------------------------------------------------
                    Dataset = CommonFxn.GetData("SELECT pRowID, DeliveryDt, ConfirmDelDt,  ExFactory, ETD " & _
                                                " FROM POItemHdr WHERE pRowID = '" & Trim(arrOneItemDtl(2)) & "' ")

                    dtPOItemHdr = Dataset.Tables(0)
                    If dtPOItemHdr.Rows.Count < 1 OrElse Trim(dtPOItemHdr.Rows(0).Item("pRowID")) = "" Then
                        strErrorMsg = "Could not get PO Item Details."
                        iError = -1 : GoTo ON_ERROR
                    End If
                    dtModLog = POFxn.CreateModLog
                    ' --------------------------------------------------------------------

                    ' Build Mode Log
                    If POFxn.SetValueToDataRowX(dtPOItemHdr.Rows(0), "DeliveryDt", Trim(arrOneItemDtl(11)), dtModLog, "036", Trim(arrOneItemDtl(2)), "POItemHdr", "Delivery date changed from #old# to #new#", "D") Then blnDirty = True
                    If POFxn.SetValueToDataRowX(dtPOItemHdr.Rows(0), "ConfirmDelDt", Trim(arrOneItemDtl(12)), dtModLog, "037", Trim(arrOneItemDtl(2)), "POItemHdr", "Conf. Delivery date changed from #old# to #new#", "D") Then blnDirty = True
                    If POFxn.SetValueToDataRowX(dtPOItemHdr.Rows(0), "ExFactory", Trim(arrOneItemDtl(14)), dtModLog, "038", Trim(arrOneItemDtl(2)), "POItemHdr", "Ex-factory date changed from #old# to #new#", "D") Then blnDirty = True
                    If POFxn.SetValueToDataRowX(dtPOItemHdr.Rows(0), "ETD", Trim(arrOneItemDtl(16)), dtModLog, "039", Trim(arrOneItemDtl(2)), "POItemHdr", "PO ETD changed from #old# to #new#", "D") Then blnDirty = True

                    ' If blnDirty Then
                    strQry &= " DeliveryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(11))) & ", " & _
                        " ConfirmDelDt = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(12))) & ", " & _
                        " ShipTargetDt = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(13))) & ", " & _
                        " ExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(14))) & ", " & _
                        " ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(16))) & ", " & _
                        " InDCDate = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(17))) & ", " & _
                        " InStoreDate = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(18))) & ", "
                End If
                ' --------------------------------------------------------------------

                ' ---- Extensions ----------------------------------------------------
                If iError >= 0 AndAlso Val(arrOneItemDtl(20)) > 0 _
                    AndAlso Trim(CommonFxn.DateCheck.DateToString(Trim(arrOneItemDtl(21)))) <> "" _
                    AndAlso Trim(CommonFxn.DateCheck.DateToString(Trim(arrOneItemDtl(22)))) <> "" _
                    AndAlso Trim(arrOneItemDtl(23)) <> "" Then

                    strNewID = CommonFxn.GenerateNewID("POItemHdrDeliveryExtension")
                    strQry1 = " INSERT INTO POItemHdrDeliveryExtension (pRowID, LocID, POItemHdrID, " & _
                        " ExtendedDt, ExFactory, ExtnRemarks, recDirty, recEnable, recUser) " & _
                        " VALUES( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(arrOneItemDtl(2)) & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(21))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(22))) & ", " & _
                        " '" & Replace(Trim(arrOneItemDtl(23)), "'", "''") & "', " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"

                    If CommonFxn.ExecuteQuery(strQry1) < 0 Then
                        strErrorMsg = "Could not save PO Extension Information."
                        iError = -1 : GoTo ON_ERROR
                    End If

                    ' Update Mod Log
                    POFxn.InsertModLog("041", Trim(arrOneItemDtl(2)), "POItemHdr", "Delivery date is extended to " & CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(Trim(arrOneItemDtl(21)))) & "")

                    ' Update PO Item Header
                    strQry &= " ExtendedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(21))) & ", " & _
                        " ExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(22))) & ", "
                End If
                ' --------------------------------------------------------------------

                ' ---- Commission ----------------------------------------------------
                If iError >= 0 AndAlso Val(arrOneItemDtl(30)) > 0 Then
                    strQry &= " CommissionCustomerPage = " & Val(arrOneItemDtl(31)) & ", CommissionVendorPage = " & Val(arrOneItemDtl(32)) & ", "
                    strQry &= " CustomerComAmtType = " & Val(arrOneItemDtl(33)) & ", VendorComAmtType = " & Val(arrOneItemDtl(34)) & ", "
                End If
                ' --------------------------------------------------------------------

                ' ---- Voyage --------------------------------------------------------
                If iError >= 0 AndAlso Val(arrOneItemDtl(40)) > 0 Then
                    strQry &= " ShipModeID = " & IIf(Trim(arrOneItemDtl(41)) = "", "null", "'" & Trim(arrOneItemDtl(41)) & "'") & ", " & _
                        " PortofLoadingID = " & IIf(Trim(arrOneItemDtl(42)) = "", "null", "'" & Trim(arrOneItemDtl(42)) & "'") & ", " & _
                        " PortofDischargeID = " & IIf(Trim(arrOneItemDtl(43)) = "", "null", "'" & Trim(arrOneItemDtl(43)) & "'") & ", " & _
                        " Destination = '" & Replace(Trim(arrOneItemDtl(44)), "'", "''") & "', "
                End If
                ' --------------------------------------------------------------------

                ' ---- Item Header --------------------------------------------------------
                If iError >= 0 AndAlso Val(arrOneItemDtl(50)) > 0 Then
                    strQry &= " ItemRepeat = " & IIf(Val(arrOneItemDtl(51)) < 0, "null", "" & Val(arrOneItemDtl(51))) & ", "
                End If
                ' --------------------------------------------------------------------

                ' ---- Update PO Item Header -----------------------------------------
                If iError >= 0 AndAlso Trim(strQry) <> "" Then
                    strQry = " UPDATE POItemHdr SET " & _
                        " " & strQry & " " & _
                        " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " WHERE pRowID = '" & Trim(arrOneItemDtl(2)) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        strErrorMsg = "Could not save PO Item Details."
                        iError = -1 : GoTo ON_ERROR
                    End If
                End If
                ' --------------------------------------------------------------------
ON_ERROR:
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") & IIf(iError < 0, 0, 1) & "`" & Trim(arrOneItemDtl(1)) & " - " & Trim(arrOneItemDtl(3)) & IIf(Trim(strErrorMsg) <> "", " - ", "") & strErrorMsg
                If iError < 0 Then intError += 1
            Next

            If intError > 0 Then ErrorCode2Msg("Could not update the activity for some of the Items")
            dtDtl = FillData()
        End Sub

        Private Sub SaveLogisticDate()
            Dim arrItemDtl(), arrOneItemDtl(), strQry As String
            Dim sPIHdrID, sOldPINo, sNewPINo As String
            Dim i, iError, intError, intPOTypeID As Integer
            Dim bVal, IsPIReceived As Boolean

            intError = 0
            arrItemDtl = Split(Trim(Request("hdBulkActionParameter")), "|~!")
            If IsNothing(arrItemDtl) Then Return


            For i = 0 To arrItemDtl.Length - 1
                If arrItemDtl(i) = "" Then Continue For
                arrOneItemDtl = Split(arrItemDtl(i), "!~|")
                If arrOneItemDtl.Length < 30 Then ReDim Preserve arrOneItemDtl(29)
                If Trim(arrOneItemDtl(0)) = "" Then Continue For

                IsPIReceived = Trim(arrOneItemDtl(10)) <> ""
                sPIHdrID = Trim(arrOneItemDtl(16)) : sOldPINo = Trim(arrOneItemDtl(17)) : sNewPINo = Trim(arrOneItemDtl(12))
                intPOTypeID = Val(arrOneItemDtl(2))
                blnShowCustomer = intPOTypeID < 50
                blnShowVendor = intPOTypeID < 10 Or intPOTypeID > 40

                strQry = " UPDATE POHdr SET " & _
                    " POVerifiedON = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(5))) & ", " & _
                    " VendorBankID = " & IIf(Trim(arrOneItemDtl(15)) <> "", "'" & Trim(arrOneItemDtl(15)) & "'", "null") & ", " & _
                    " CustomerBankID = " & IIf(Trim(arrOneItemDtl(26)) <> "", "'" & Trim(arrOneItemDtl(26)) & "'", "null") & ", "

                '' -----------Generate PI ID ---------------------------------
                If IsPIReceived AndAlso Trim(sNewPINo) <> "" AndAlso Trim(sOldPINo) <> Trim(sNewPINo) Then '  AndAlso (Trim(sPIHdrID) = "" OrElse Trim(sOldPINo) <> "")
                    sPIHdrID = FrontObject.RetrieveInfo("POHdr", IIf(blnShowCustomer, "CustomerID", "CompanyID") & " = '" & Replace(Trim(arrOneItemDtl(6)), "'", "''") & "' " _
                                                             & " AND " & IIf(blnShowVendor, "VendorID", "CompanyID") & " = '" & Replace(Trim(arrOneItemDtl(7)), "'", "''") & "' " _
                                                             & " AND PINo = '" & Replace(Trim(sNewPINo), "'", "''") & "'" _
                                                             & " AND ISNULL(PINo,'') <> '' AND PIHdrID is not null", _
                                                             "  ISNULL(MAX(PIHdrID),'')")
                    If Trim(sPIHdrID) = "" Then sPIHdrID = FrontObject.GenerateNewPIHdrID("POHdr", "PIHdrID")
                    If Trim(sOldPINo) <> Trim(sNewPINo) Then strQry &= " PIHdrID = '" & sPIHdrID & "', "
                End If
                '' -----------------------------------------------------------

                '' -------------- LC Updation --------------------------------
                bVal = Val(arrOneItemDtl(20)) < 1
                strQry &= " LCNotRequired = " & Val(arrOneItemDtl(20)) & ", " & _
                    " LCExpectedON = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(21))), "null") & ", " & _
                    " LCReceivedON = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(22))), "null") & ", "

                bVal = Val(arrOneItemDtl(20)) < 1 AndAlso Trim(arrOneItemDtl(22)) <> ""
                strQry &= " LCNo= '" & IIf(bVal, Replace(Trim(arrOneItemDtl(23)), "'", "''"), "") & "', " & _
                    " LCDate = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(24))), "null") & ", " & _
                    " LCExpiryON = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(25))), "null") & ",  "

                strQry &= " PriceTermID = " & IIf(Trim(arrOneItemDtl(30)) = "", "Null", "'" & Trim(arrOneItemDtl(30)) & "'") & ", " & _
                    " PaymentID = " & IIf(Trim(arrOneItemDtl(31)) = "", "Null", "'" & Trim(arrOneItemDtl(31)) & "'") & ", " & _
                    " ShipmentTerms = " & IIf(Trim(arrOneItemDtl(32)) = "", "Null", "'" & Trim(arrOneItemDtl(32)) & "'") & " "
                strQry &= " WHERE pRowID = '" & Trim(arrOneItemDtl(0)) & "' "
                iError = CommonFxn.ExecuteQuery(strQry)
                '' -----------------------------------------------------------

                If iError = 0 AndAlso Trim(sPIHdrID) <> "" Then
                    bVal = IsPIReceived AndAlso Trim(sNewPINo) <> ""
                    strQry = " UPDATE POHdr SET "
                    strQry &= " PIReceivedON = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(10))) & ", " & _
                        " PIDate = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(11))), "null") & ", " & _
                        " PINO = '" & IIf(bVal, Replace(Trim(arrOneItemDtl(12)), "'", "''"), "") & "', " & _
                        " PIModifiedON = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(13))), "null") & ", " & _
                        " PISentON = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrOneItemDtl(14))), "null") & ", " & _
                        " PIHdrID = '" & IIf(bVal, Trim(sPIHdrID), "") & "' "
                    strQry &= "  WHERE PIHdrID = '" & Trim(sPIHdrID) & "' "
                    If Not bVal Then strQry &= " AND pRowID = '" & Trim(arrOneItemDtl(0)) & "' "

                    iError = CommonFxn.ExecuteQuery(strQry)
                End If

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") & IIf(iError < 0, 0, 1) & "`" & Trim(arrOneItemDtl(1))
                If iError < 0 Then intError += 1
            Next
            If intError > 0 Then ErrorCode2Msg("Could not update the activity for some of the Items")
            dtDtl = FillData()
        End Sub

        Protected Sub btnUpTnA_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpTnA.ServerClick
            Dim strDateTypeSelection, arrTemp(), arrVal(), sErrorMsg As String
            Dim i, iError, intError As Integer

            ' ---- Get Form Data ------------------------------------------------------------
            strDateTypeSelection = Trim(Request("hdSaveTnA"))
            If strDateTypeSelection = "" Then Exit Sub

            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            arrTemp = Split(Trim(Request("hdBulkActionParameter")), "|~!")
            If IsNothing(arrTemp) Then Exit Sub
            ' -------------------------------------------------------------------------------

            ' ---- Generate TnA --------------------------------------------------
            strRemoveStatus = ""
            For i = 0 To arrTemp.Length - 1
                iError = 0 : sErrorMsg = ""
                arrVal = Split(arrTemp(i), "!~|")
                If arrVal.Length < 5 OrElse Trim(arrVal(0)) = "" OrElse Trim(arrVal(4)) = "" OrElse Trim(arrVal(10)) = "" Then iError = -1
                If iError >= 0 Then
                    sErrorMsg = GeneratePOTnA(Trim(arrVal(4)), strDateTypeSelection, Trim(arrVal(10)))
                    If Trim(sErrorMsg) <> "" Then iError = -1
                End If
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") & IIf(iError < 0, 0, 1) & "`" & Trim(arrVal(1)) & " " & Trim(arrVal(3)) & " " & Trim(arrVal(5)) & IIf(Trim(sErrorMsg) <> "", " - ", "") & sErrorMsg
                If iError < 0 Then intError += 1
            Next

            If intError > 0 Then ErrorCode2Msg("Could not generate TnA for some of the Items")
            ' --------------------------------------------------------------------
            dtDtl = FillData()
        End Sub

        Private Function GeneratePOTnA(ByVal strPOItemDtlID As String, ByVal strDateTypeSelection As String, ByVal strDates As String) As String
            Dim arrDateTypeSelection(), arrDate(), strStartDate, strEndDate, strView As String
            Dim intError, intDaysDifference As Integer
            Dim dtStartDt, dtEndDt As Object

            ' ---- Get Date Selection --------------------------------------------
            arrDateTypeSelection = Split(strDateTypeSelection, "~")
            If arrDateTypeSelection.Length < 2 Then ReDim Preserve arrDateTypeSelection(1)
            ' --------------------------------------------------------------------

            ' ---- Get Dates -----------------------------------------------------
            arrDate = Split(strDates, Chr(7))
            If arrDate.Length < 20 Then ReDim Preserve arrDate(19)
            strStartDate = Trim(arrDate(Val(arrDateTypeSelection(0))))
            strEndDate = Trim(arrDate(10 + Val(arrDateTypeSelection(1))))
            ' --------------------------------------------------------------------

            ' ---- Validate Dates ------------------------------------------------
            ' Start Date
            strView = FrontObject.IsHoliday(strStartDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strStartDate = FrontObject.GetWorkingDay(strStartDate, 0, 1)
            End If

            ' Delivery Target
            strView = FrontObject.IsHoliday(strEndDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strEndDate = FrontObject.GetWorkingDay(strEndDate, 0, -1)
            End If

            ' Day Difference
            intDaysDifference = CommonFxn.DateCheck.GetStringDatesDifference(strStartDate, strEndDate, 0)
            If intDaysDifference < 0 Then Return "Incorrect date range."
            ' -------------------------------------------------------------------------------

            ' ---- Validate Dates ------------------------------------------------
            intError = 0 : dtStartDt = DBNull.Value : dtEndDt = DBNull.Value
            Try
                dtStartDt = CommonFxn.DateCheck.GetStringToDate(strStartDate, 0)
                dtEndDt = CommonFxn.DateCheck.GetStringToDate(strEndDate, 0)
            Catch ex As Exception
                intError = 1
            End Try

            If intError < 1 Then If IsDBNull(dtStartDt) Or IsDBNull(dtEndDt) Then intError = 1
            If intError < 1 Then If CommonFxn.DateCheck.GetDatesDifference(dtStartDt, dtEndDt) < 1 Then intError = 1
            If intError > 0 Then Return "The TnA Start / End Date is invalid.  Could not generate TnA."
            ' --------------------------------------------------------------------

            ' ---- Generate TnA --------------------------------------------------
            If Not POFxn.GeneratePOTnA(strPOItemDtlID, dtStartDt, dtEndDt) Then Return "Could not generate TnA for some of the Items"
            ' --------------------------------------------------------------------

            Return ""
        End Function

        Protected Sub btnUpReviseTnA_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpReviseTnA.ServerClick
            Dim arrTemp(), arrVal(), strView, strReviseTnAEndDate As String
            Dim i, iError, intError As Integer
            Dim dtRevisedTnAEndDt As Object

            ' ---- Get Form Data ------------------------------------------------------------
            strReviseTnAEndDate = Trim(Request("hdRevisedTnAEndDt"))
            If Trim(strReviseTnAEndDate) = "" Then Exit Sub

            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            arrTemp = Split(Trim(Request("hdBulkActionParameter")), "|~!")
            If IsNothing(arrTemp) Then Exit Sub
            ' -------------------------------------------------------------------------------

            ' -- Server side Validation -----------------------------------------------------
            ' Delivery Target
            strView = FrontObject.IsHoliday(strReviseTnAEndDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strReviseTnAEndDate = FrontObject.GetWorkingDay(strReviseTnAEndDate, , -1)
                ErrorCode2Msg("Cannot target delivery on " & strView & ", use " & strReviseTnAEndDate & " instead")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ---- Validate Dates -----------------------------------------------------------
            intError = 0 : dtRevisedTnAEndDt = DBNull.Value
            Try
                dtRevisedTnAEndDt = CommonFxn.DateCheck.GetStringToDate(strReviseTnAEndDate)
            Catch ex As Exception
                intError = 1
            End Try
            If intError < 1 Then If IsDBNull(dtRevisedTnAEndDt) Then intError = 1
            If intError > 0 Then
                ErrorCode2Msg("The TnA End Date is invalid.  Could not revise TnA.")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ---- Revise TnA ---------------------------------------------------------------
            intError = 0
            For i = 0 To arrTemp.Length - 1
                iError = 0
                arrVal = Split(arrTemp(i), "!~|")
                If arrVal.Length < 5 OrElse Trim(arrVal(0)) = "" OrElse Trim(arrVal(4)) = "" Then iError = -1
                If iError >= 0 Then If Not POFxn.RevisePOTnA(Trim(arrVal(4)), dtRevisedTnAEndDt) Then iError = -1
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") & IIf(iError < 0, 0, 1) & "`" & Trim(arrVal(1)) & " " & Trim(arrVal(3)) & " " & Trim(arrVal(5))
                If iError < 0 Then intError += 1
            Next

            If intError > 0 Then ErrorCode2Msg("Could not revise TnA for some of the Items")
            ' -------------------------------------------------------------------------------
            dtDtl = FillData()
        End Sub

        Private Sub btnUpAddActivity_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpAddActivity.ServerClick
            Dim i, iNewActivityType, iPOTypeID, iError, intError, iActivityStage As Integer
            Dim strQry, strView, arrTemp(), arrVal(), arrAct(), strNewRowID, sNewActivityID, sEstimatedDt, sStartEstimatedDt, sActualDt, _
                 sStartActualDt, sSubTeamID, sSubTeamType, sSubActivityID, sSubActEstimatedDt, sErrorMsg, sCompareValue, sCompareWithCaption As String
            Dim dtPOTeam As DataTable
            Dim drPOTeam() As DataRow

            ' ---- Get Form Data -------------------------------------------------
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            arrTemp = Split(Trim(Request("hdBulkActionParameter")), "|~!")
            If IsNothing(arrTemp) Then Exit Sub

            arrAct = Split(Trim(Request("hdActivityDetails")), "!~|")
            If IsNothing(arrAct) Then Exit Sub
            If arrAct.Length < 25 Then ReDim Preserve arrAct(24)

            sNewActivityID = Trim(arrAct(0))
            iNewActivityType = Val(arrAct(1))
            sSubTeamType = Trim(arrAct(2)) ' Mid(Trim(arrVals(2)), 3, 10)
            If Trim(sNewActivityID) = "" Then Exit Sub
            iActivityStage = Val(FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(sNewActivityID) & "' ", "ISNULL(numVal6,0)"))
            ' -------------------------------------------------------------------------------

            ' -- Add Activity ---------------------------------------------------------------
            intError = 0 : strRemoveStatus = ""
            For i = 0 To arrTemp.Length - 1
                If Trim(arrTemp(i)) = "" Then Continue For
                arrVal = Split(Trim(arrTemp(i)), "!~|")
                If arrVal.Length < 20 Then ReDim Preserve arrVal(19)
                If Trim(arrVal(0)) = "" OrElse Trim(arrVal(4)) = "" Then Continue For
                iPOTypeID = Val(arrVal(7))
                iError = 0 : sErrorMsg = "" : sSubTeamID = ""

                ' -- Check Activity -------------------------------------------------------------
                strView = FrontObject.RetrieveInfo("POTnA", "POItemDtlRowID = '" & Trim(arrVal(4)) & "' And ActivityID = '" & Trim(sNewActivityID) & "' ", "Count(*)")
                If Val(strView) > 0 Then
                    sErrorMsg &= "Activity already exist." : iError = -1 : GoTo ON_ERROR
                End If
                ' -------------------------------------------------------------------------------

                ' -- Server side Validation -----------------------------------------------------
                sEstimatedDt = GetActivityDate(Trim(arrVal(10)), Val(arrAct(5)), Trim(arrAct(6)), Val(arrAct(7)), Val(arrAct(8)))
                If Trim(sEstimatedDt) = "" Then
                    sErrorMsg &= "Target Date is Blank." : iError = -1 : GoTo ON_ERROR
                End If

                If iError >= 0 Then
                    strView = CheckHoliday(sEstimatedDt)
                    While strView <> ""
                        sEstimatedDt = FrontObject.GetWorkingDay(sEstimatedDt, , -1)
                        strView = CheckHoliday(sEstimatedDt)
                    End While
                    If Trim(strView) <> "" Then
                        sErrorMsg &= Trim(strView) : iError = -1 : GoTo ON_ERROR
                    End If
                End If

                sActualDt = GetActivityDate(Trim(arrVal(10)), Val(arrAct(10)), Trim(arrAct(11)), Val(arrAct(12)), Val(arrAct(13)))
                If iError >= 0 Then
                    strView = CheckHoliday(sActualDt)
                    If Trim(strView) <> "" Then
                        sErrorMsg &= Trim(strView) : iError = -1 : GoTo ON_ERROR
                    End If
                End If

                sCompareValue = "" : sCompareWithCaption = ""
                If iError >= 0 AndAlso iActivityStage < 5 Then
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(iPOTypeID < 50, "21", "31") & "~53")) < 2 Then
                        sCompareValue = Trim(arrVal(11)) : sCompareWithCaption = "Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(iPOTypeID < 50, "21", "31") & "~22"))
                    ElseIf Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(iPOTypeID < 50, "21", "31") & "~53")) = 2 Then
                        sCompareValue = Trim(arrVal(12)) : sCompareWithCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(iPOTypeID < 50, "21", "31") & "~25"))
                    End If
                    If Trim(sCompareValue) <> "" Then sCompareValue = CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(sCompareValue))

                    If Trim(sCompareValue) <> "" AndAlso CommonFxn.DateCheck.GetStringDatesDifference(sCompareValue, sEstimatedDt, 0) >= 0 Then
                        sErrorMsg &= "New Activity Cannot be added beyond the " & sCompareWithCaption & ", which is " & sCompareValue
                        iError = -1 : GoTo ON_ERROR
                    End If
                End If

                sStartEstimatedDt = "" : sStartActualDt = ""
                If iError >= 0 Then
                    If InStr("__2__3__", "_" & Format(iNewActivityType, "0") & "_") > 0 Then
                        If Val(arrAct(15)) < 20 Then
                            sStartEstimatedDt = GetActivityDate(Trim(arrVal(10)), Val(arrAct(15)), Trim(arrAct(16)), Val(arrAct(17)), Val(arrAct(18)))
                        Else
                            sStartEstimatedDt = GetActivityDateFromDate(sEstimatedDt, Val(arrAct(15)), Val(arrAct(17)), Val(arrAct(18)))
                        End If

                        If Trim(sStartEstimatedDt) = "" Then
                            sErrorMsg &= "Submission Target Date is Blank." : iError = -1 : GoTo ON_ERROR
                        End If

                        If iError >= 0 Then
                            strView = CheckHoliday(sStartEstimatedDt)
                            While strView <> ""
                                sStartEstimatedDt = FrontObject.GetWorkingDay(sStartEstimatedDt, , -1)
                                strView = CheckHoliday(sStartEstimatedDt)
                            End While
                            If Trim(strView) <> "" Then
                                sErrorMsg &= Trim(strView) : iError = -1 : GoTo ON_ERROR
                            End If
                        End If

                        If Val(arrAct(20)) < 20 Then
                            sStartActualDt = GetActivityDate(Trim(arrVal(10)), Val(arrAct(20)), Trim(arrAct(21)), Val(arrAct(22)), Val(arrAct(23)))
                        Else
                            sStartActualDt = GetActivityDateFromDate(sEstimatedDt, Val(arrAct(20)), Val(arrAct(22)), Val(arrAct(23)))
                        End If

                        If iError >= 0 Then
                            strView = CheckHoliday(sStartActualDt)
                            If Trim(strView) <> "" Then
                                sErrorMsg &= Trim(strView) : iError = -1 : GoTo ON_ERROR
                            End If
                        End If
                    Else
                        sStartEstimatedDt = sEstimatedDt
                        sStartActualDt = sActualDt
                    End If
                End If

                If iError >= 0 Then
                    dtPOTeam = POFxn.GetPOTeamList(Trim(arrVal(0)))
                    If Not IsNothing(dtPOTeam) OrElse dtPOTeam.Rows.Count < 1 Then
                        drPOTeam = dtPOTeam.Select("TeamTypeID = '" & Format(Val(sSubTeamType), "00") & "' ")
                        If drPOTeam.Length > 0 Then
                            sSubTeamID = Trim(drPOTeam(0).Item("TeamID"))
                        Else : sSubTeamID = Trim(arrVal(6))
                        End If
                    End If
                End If
                ' -------------------------------------------------------------------------------

                ' -- Get Sub Activity ID --------------------------------------------------------
                sSubActivityID = "" : sSubActEstimatedDt = ""
                If InStr("__5__6__7__8__", "_" & Format(iNewActivityType, "0") & "_") > 0 Then
                    sSubActivityID = POFxn.GetFirstSubActivity(sNewActivityID, iPOTypeID)
                    If Trim(sSubActivityID) <> "" Then sSubActEstimatedDt = IIf(Trim(sStartEstimatedDt) <> "", sStartEstimatedDt, sEstimatedDt)
                End If
                ' -------------------------------------------------------------------------------

                ' Add Activity
                If iError >= 0 Then
                    strNewRowID = CommonFxn.GenerateNewID("POTnA")
                    strQry = " INSERT INTO POTNA (pRowID, LocID, POItemDtlRowID, ActivityID, NotRqd," & _
                        " sysEstimated, StartsysEstimated, StartEstimatedDt, EstimatedDt, StartActualDt, ActualDt,  " & _
                        " SubTeamID, SubTeamType, SubActDueID, SubActEstimatedDt, recEnable, recDirty, recUser) " & _
                        " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(arrVal(4)) & "', '" & Trim(sNewActivityID) & "', 0, NULL, NULL, " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(sStartEstimatedDt) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(sEstimatedDt) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(sStartActualDt) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(sActualDt) & ", " & _
                        " '" & sSubTeamID & "', '" & sSubTeamType & "', " & _
                        " " & IIf(Trim(sSubActivityID) = "", "NULL", "'" & Trim(sSubActivityID) & "'") & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(sSubActEstimatedDt) & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "') "
                    iError = CommonFxn.ExecuteQuery(strQry)
                End If

                ' Update POItemDtl
                If iError >= 0 Then If Not POFxn.UpdatePOItemProductionQty(Trim(arrVal(4))) Then iError = -1
ON_ERROR:
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") & IIf(iError < 0, 0, 1) & "`" & Trim(arrVal(1)) & " " & Trim(arrVal(3)) & " " & Trim(arrVal(5)) & IIf(Trim(sErrorMsg) <> "", " - ", "") & sErrorMsg
                If iError < 0 Then intError += 1
            Next

            If intError > 0 Then ErrorCode2Msg("Could not add activity into some of the TnAs")
            ' -------------------------------------------------------------------------------
            dtDtl = FillData()
        End Sub

        Function GetActivityDate(ByVal sTnADates As String, ByVal iDateType As Integer, ByVal sDate As String, ByVal iDayAddType As Integer, ByVal iDays As Integer) As String
            Dim arrDate() As String
            Dim dtDate As Date

            If iDateType < 1 Then Return ""
            If iDateType = 1 Then Return CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(sDate))

            ' ---- Get Dates -----------------------------------------------------
            arrDate = Split(sTnADates, Chr(7))
            If arrDate.Length < 20 Then ReDim Preserve arrDate(21)
            sDate = Trim(arrDate(iDateType - 2))
            If Trim(sDate) = "" Then Return ""
            ' --------------------------------------------------------------------

            ' ---- Validate Dates ------------------------------------------------
            dtDate = Nothing
            Try
                dtDate = Convert.ToDateTime(CommonFxn.DateCheck.GetStringToDate(sDate))
            Catch ex As Exception
                Return ""
            End Try
            If IsNothing(dtDate) Then Return ""
            If iDays > 0 Then dtDate = dtDate.AddDays(IIf(iDayAddType > 0, (0 - iDays), iDays))
            ' --------------------------------------------------------------------

            Return CommonFxn.DateCheck.DateToString(dtDate)
        End Function

        Function GetActivityDateFromDate(ByVal sDate As String, ByVal iDateType As Integer, ByVal iDayAddType As Integer, ByVal iDays As Integer) As String
            Dim dtDate As Date
            If iDateType < 20 Then Return ""

            ' ---- Validate Dates ------------------------------------------------
            dtDate = Nothing
            Try
                dtDate = Convert.ToDateTime(CommonFxn.DateCheck.GetStringToDate(sDate))
            Catch ex As Exception
                Return ""
            End Try
            If IsNothing(dtDate) Then Return ""
            If iDays > 0 Then dtDate = dtDate.AddDays(IIf(iDayAddType > 0, (0 - iDays), iDays))
            ' --------------------------------------------------------------------

            Return CommonFxn.DateCheck.DateToString(dtDate)
        End Function

        Function CheckHoliday(ByVal sDate As String) As String
            Dim strView As String
            If Trim(sDate) = "" Then Return ""
            strView = FrontObject.IsHoliday(sDate, 0)
            If Trim(strView) = "" OrElse blnCanPlanOnHoliday Then Return ""
            sDate = FrontObject.GetWorkingDay(sDate, , -1)
            Return "Cannot Plan on " & strView & ", use " & sDate & " instead."
        End Function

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
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POLogisticDetails,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("POLOGISTICJS", "Scripts/POLogistic.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('POBULKFORMATE_" & Format(intPOMode, "00") & "', POLogisticDetails, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append(scScript & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object ----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- C1 Calendar ----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ---------------------------------------------------------------------

            ' ---- Set Checkbox ----------------------------------------------------
            If intPOMode < 1 Then
                sbScript.Append("OnClickCheckALL(" & Chr(34) & "POVerifiedON" & Chr(34) & ",1);" & vbNewLine)
                sbScript.Append("OnClickCheckALL(" & Chr(34) & "PIDetails" & Chr(34) & ",11);" & vbNewLine)
                sbScript.Append("OnClickCheckALL(" & Chr(34) & "LCDetails" & Chr(34) & ",21);" & vbNewLine)
                sbScript.Append("OnClickCheckALL(" & Chr(34) & "TermDetails" & Chr(34) & ",31);" & vbNewLine)
            ElseIf intPOMode = 1 Then
                sbScript.Append("OnClickCheckALL(" & Chr(34) & "DeliveryDates" & Chr(34) & ",100);" & vbNewLine)
                sbScript.Append("OnClickCheckALL(" & Chr(34) & "Extensions" & Chr(34) & ",110);" & vbNewLine)
                sbScript.Append("OnClickCheckALL(" & Chr(34) & "Commission" & Chr(34) & ",120);" & vbNewLine)
                sbScript.Append("OnClickCheckALL(" & Chr(34) & "Voyage" & Chr(34) & ",130);" & vbNewLine)
            End If
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub
#End Region

    End Class
End Namespace
