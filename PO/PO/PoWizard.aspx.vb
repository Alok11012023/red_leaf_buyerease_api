Namespace BuyerEaseBH

    Partial Class POWizard
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtContextInfo, dtPODtl, dtFormConfig As New DataTable

        Public strOptionID, strPOTypeID, strPOTypeDescr, strRemoveStatus, strPOItemHdrRowID, strShowNoShowValue, strJSValue, _
                            strStartDate, strEndDate, strReviseTnAEndDate, strNewActivityID, strNewActivityDs As String
        Public intMode, intRefreshParent, intNewActivityType As Integer
        Public blnEdit, blnExtend, blnExtendMulti, blnCanPlanTnA, blnCommission, blnAcrossPOForSKU, IsPOApprovalEnabled, blnCanPlanOnHoliday, blnCanAddActivity, _
            blnCanEditVoyage, blnCanTnA, blnCanReviseTnA, blnCanEditExtend As Boolean
        Public blnShowCompany, blnShowCustomer, blnShowVendor, blnShowCommercialInfo, blnChangeCommType As Boolean
        Public intExShowDeliveryDates, intExShowExtensions, intExShowCommission, intExShowVoyage, intExShowPOTnA As FrontCommon.FormContentShow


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

#Region " Load Data "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(POWizard))
            Page.MaintainScrollPositionOnPostBack = True
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Request("OptionID")
            strPOItemHdrRowID = Trim(Request("POItemHdrRowID"))
            'blnAcrossPOForSKU = False
            blnAcrossPOForSKU = IIf(Val(Request("AcrossPO")) > 0, True, False)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            ' intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()
            Me.Title = IIf(blnAcrossPOForSKU, "Item", strPOTypeDescr) & " Wizard"
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("POWIZARD")
            intExShowDeliveryDates = FrontObject.GetFormConfig(dtFormConfig, "DeliveryDates")
            intExShowExtensions = FrontObject.GetFormConfig(dtFormConfig, "Extensions")
            intExShowCommission = FrontObject.GetFormConfig(dtFormConfig, "Commission")
            intExShowVoyage = FrontObject.GetFormConfig(dtFormConfig, "Voyage")
            intExShowPOTnA = FrontObject.GetFormConfig(dtFormConfig, "POTnA")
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
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function
#End Region
        Private Function LoadData() As Boolean
            Dim strSql As String

            If CommonFxn.User.ContactType > 0 Then Return False
            ' ------- Get Context Data --------------------------------------
            If blnAcrossPOForSKU Then       ' Load SKU details
                strSql = " Select POItemDtl.ItemID, POItemHdr.pRowID As ItemHdrRowID, POItemHdr.Status, POHdr.OrderType, POHdr.POType, " & _
                    " POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                    " POItemHdr.CustomerItemRef, POItemHdr.CustomerItemRef2, POItemHdr.CustomerItemDescr, " & _
                    " ISNULL(itm.ItemNo,'') As ItemNo, ISNULL(itm.ItemDescr,'') As Particulars, " & _
                    " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode, " & _
                    " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, " & _
                    " getdate() as SysDt " & _
                    " From POItemHdr " & _
                    " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    " Inner Join ItemMst itm On itm.pRowID = POItemHdr.ItemID  " & _
                    " Inner Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = PoTnA.ActivityID " & _
                    " Where POItemHdr.pRowID = '" & Trim(strPOItemHdrRowID) & "' " & _
                    "       And Convert(int, POHdr.Status) <= 20 And POItemHdr.Status <= 20 "
                strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            Else                            ' Load PO Details
                strSql = " Select POHdr.pRowID As POID, POHdr.Status, POHdr.OrderType, POHdr.POType, " & _
                    " POHdr.IIPONo As IIPONo, POHdr.ReciptDate, " & _
                    " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                    " POHdr.BuyerPODt, POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                    " POHdr.VendorID, vend.DisplayName As VendorName, " & _
                    " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                    " ISNULL(POHdr.MRTeam,'')  As MRTeamID, ISNULL(stMR.UserName,'') As MRTeam,  " & _
                    " ISNULL(POHdr.LRID,'') As LRTeamID,  ISNULL(stLR.UserName,'') As LRTeam, " & _
                    " ISNULL(POHdr.QRID,'') As QRTeamID, ISNULL(stQR.UserName,'') As QRTeam, " & _
                    " ISNULL(POHdr.QPAID,'') QPATeamID,  ISNULL(stQPA.UserName,'') As QPATeam, POItemHdr.pRowID As ItemHdrRowID, " & _
                    " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode, " & _
                    " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, " & _
                    " getdate() as SysDt " & _
                    " From POItemHdr " & _
                    " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                    " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                    " Left Join AssoHeader co on co.pRowID = POHdr.CompanyID " & _
                    " Left Join SubTeamHeader stMR on stMR.pRowID = POHdr.MRTeam " & _
                    " Left Join SubTeamHeader stLR on stLR.pRowID = POHdr.LRID " & _
                    " Left Join SubTeamHeader stQR on stQR.pRowID = POHdr.QRID " & _
                    " Left Join SubTeamHeader stQPA on stQPA.pRowID = POHdr.QPAID " & _
                    " Where POItemHdr.pRowID = '" & Trim(strPOItemHdrRowID) & "' " & _
                    "       /* And Convert(int, POHdr.Status) <= 20 And POItemHdr.Status <= 20 */ "
                strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            End If
            Dataset = CommonFxn.GetData(strSql)
            dtContextInfo = Dataset.Tables(0)
            If dtContextInfo.Rows.Count < 1 Then Return False
            'If dtContextInfo.Rows(0).Item("TeamMode") < 1 Then Return False
            '----------------------------------------------------------------------------

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtContextInfo.Rows(0).Item("POType")
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0
            blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypeID) < 50, "301015", "302015") & "011") _
                Or Not CommonFxn.GetOption(IIf(Val(strPOTypeID) < 50, "301015", "302015") & "044")
            blnChangeCommType = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "043")
            '------------------------------------------------------------------

            ' ------- Get Context Data --------------------------------------
            If blnAcrossPOForSKU Then       ' Load TnA with PO details for the selected SKU
            Else                            ' Load TnA with SKU details for the selected PO
                strSql = " Select POItemHdr.pRowID As POItemHdrRowID, POHdr.pRowID As POID, " & _
                    " POItemHdr.Status, POHdr.OrderType, POItemHdr.HotStatus, " & _
                    " ISNULL(HdrItm.ItemNo,'') As ItemNo, ISNULL(HdrItm.ItemDescr,'') As ItemDescr, " & _
                    " POItemHdr.ItemSet, POItemHdr.CustomerItemRef, POItemHdr.CustomerItemRef2, POItemHdr.VendorItemRef, POItemHdr.CustomerItemDescr, " & _
                    " ISNULL(POItemHdr.ColorID,'') As ColorID, ISNULL(gdHdrColor.MainDescr,'') As ColorDescr, " & _
                    " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt) As ShipTargetDt, " & _
                    " POItemHdr.ETD, POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                    " POItemHdr.InDCDate As InDCDate, POItemHdr.InStoreDate As InStoreDate, " & _
                    " POHdr.PaddingDays, ISNULL(shp.NumVal1, 0) as ShipTermDays, " & _
                    " POHdr.ReciptDate, POHdr.BuyerPODt, " & _
                    " ISNULL(POHdr.CustomerID,'') As CustomerID, ISNULL(POHdr.VendorID,'') As VendorID, " & _
                    " ISNULL(POHdr.DeptID,'') As DeptID, ISNULL(HdrItm.ProdID,'') As ProductID, " & _
                    " POItemHdr.CommissionCustomerPage, POItemHdr.CommissionVendorPage, POItemHdr.CustomerComAmtType, POItemHdr.VendorComAmtType, " & _
                    " LatestDelDt = (Case When DateDiff( d, POHdr.ReciptDate, ISNULL(POItemHdr.ExtendedDt, ISNULL(POItemHdr.ConfirmDelDt, POHdr.ReciptDate)) ) > 0 Then ISNULL(POItemHdr.ExtendedDt, ISNULL(POItemHdr.ConfirmDelDt, POHdr.ReciptDate)) Else POHdr.ReciptDate End), " & _
                    " DateAdd(d, (DateDiff(d, POHdr.ReciptDate, ISNULL(POItemHdr.ExtendedDt, POItemHdr.ConfirmDelDt)) * " & (CommonFxn.Company.Company.Item("ExtensionPage") / 100) & "), ISNULL(POItemHdr.ExtendedDt, POItemHdr.ConfirmDelDt)) As MaxExtendedDt, " & _
                    " ISNULL(POItemHdr.ShipModeID,'') as ShipModeID, ISNULL(gdShipVia.MainDescr, '') ShipMode, " & _
                    " ISNULL(POItemHdr.PortofLoadingID,'') as PortofLoadingID, ISNULL(gdLoading.MainDescr, '') as PortofLoading, " & _
                    " ISNULL(POItemHdr.PortofDischargeID,'') as PortofDischargeID, ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, POItemHdr.Destination as Destination, " & _
                    " " & _
                    " (Select Max(POItemDtl.EndDt) From POItemDtl Where POItemDtl.POItemHdrID = POItemHdr.pRowID) As MaxTnAEndDt, " & _
                    " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = POItemHdr.pRowID) As NoOfExtension " & _
                    " " & _
                    " From POItemHdr " & _
                    " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    " Left Join ItemMst HdrItm On HdrItm.pRowID = POItemHdr.ItemID  " & _
                    " Left join GenMst gdHdrColor On gdHdrColor.pGenRowID = POItemHdr.ColorID And gdHdrColor.GenID = '010' " & _
                    " Left Join GenMst shp On shp.pGenRowID = POHdr.ShipmentTerms " & _
                    " Left join GenMst gdShipVia On gdShipVia.pGenRowID = POItemHdr.ShipModeID " & _
                    " Left Join GenMst gdLoading On gdLoading.pGenRowID = POItemHdr.PortofLoadingID " & _
                    " Left Join GenMst gdDischarge On gdDischarge.pGenRowID = POItemHdr.PortofDischargeID " & _
                    " Where POHdr.pRowID = '" & Trim(dtContextInfo.Rows(0).Item("POID")) & "' " & _
                    "       And (Convert(int, POHdr.Status) <= 20 Or Convert(int, POHdr.Status) = 70) And POItemHdr.Status <= 20 "
            End If

            Dataset = CommonFxn.GetData(strSql)
            dtPODtl = Dataset.Tables(0)
            If dtPODtl.Rows.Count < 1 Then Return False
            '----------------------------------------------------------------------------

            ' ------- Set Date Range ----------------------------------------------------
            If Trim(strReviseTnAEndDate) = "" Then
                strReviseTnAEndDate = CommonFxn.DateCheck.DateToString(dtPODtl.Rows(0).Item("MaxTnAEndDt"))
            End If
            ' ---------------------------------------------------------------------------

            ' ===========================================================================================================

            ' -- User Rights ------------------------------------------------------------
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnExtendMulti = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "032")
            If blnExtendMulti Then blnExtend = blnExtendMulti
            If Not blnExtend Then blnExtend = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")
            blnCommission = Val(strPOTypeID) < 20 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "036")
            blnCanPlanTnA = CommonFxn.GetOption("301016011")
            intMode = 2
            btnUpDeliveryDates.Visible = intMode > 0 And (blnEdit)
            '----------------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayContextHeader()
            If blnAcrossPOForSKU Then       ' Display SKU details
                DisplaySKUHeader()
            Else                            ' Display PO Details
                DisplayPOHeader()
            End If
        End Sub
        Public Sub DisplayDetails()
            If blnAcrossPOForSKU Then       ' Display PO details for SKU
                DisplayPODetailsForSKU()
            Else                            ' Display SKU Details for PO
                DisplaySKUDetailsForPO()
            End If
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCommissionPage(ByVal strAssoMainID As String, ByVal strAssoID As String, ByVal strDeptID As String, ByVal strProdID As String) As Double
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            POFxn = New POClass(CommonFxn)
            GetCommissionPage = POFxn.GetCommissionPage(strAssoMainID, strAssoID, strDeptID, strProdID)
        End Function
#Region " Display PO Data "
        Public Sub DisplayPOHeader()
            ' -- Customer, Buyer PO No. & Date --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Customer", "Company") & "&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
            If blnShowCustomer Then
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CustomerName") & "</a>")
            Else
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CompanyName") & "</a>")
            End If

            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " No.&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
            Response.Write("" & dtContextInfo.Rows(0).Item("BuyerPONo") & "")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " Date&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("BuyerPODt")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Vendor, PO No. & Receipt Date --------------------------------------------
            Response.Write("<TR>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            If blnShowVendor Then
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("VendorName") & "</a>")
            Else
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CompanyName") & "</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21"))) & "&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & ")' class='questions'>")
            Response.Write(Trim(dtContextInfo.Rows(0).Item("IIPONo")) & "</a>")
            If dtContextInfo.Rows(0).Item("OrderType") > 0 Then Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & IIf((Not IsPOApprovalEnabled And dtContextInfo.Rows(0).Item("Status") > 0) Or (IsPOApprovalEnabled And dtContextInfo.Rows(0).Item("Status") < 70), " /", "") & "</sup></span>")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(0).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & "</sup></span>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Receipt Date", "Issue Date") & "&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ReciptDate")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------


        End Sub
        Public Sub DisplaySKUDetailsForPO()
            ' ================== Row 1 ============================================================================================================
            Response.Write("<tr>")
            Response.Write("<td rowspan='3' nowrap align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold XXSmall'>Sr.<br />No.</td>")
            Response.Write("<td rowspan='3' colspan='4' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "76~21~32", "76~31~32"))) & "</td>")
            Response.Write("<td rowspan='3' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold XXSmall'>Item<br />Description</td>")

            ' --- Delivery Dates ----------------------------------------------------
            Response.Write("<td name='exHdrDeliveryDates' id='exHdrDeliveryDates' " _
                & " style='display: " & IIf(intExShowDeliveryDates = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " width='1%' onclick='javascript:CloseTree(" & Chr(34) & "DeliveryDates" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='silver BorderTopSilver AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td name='exHdrDeliveryDates' id='exHdrDeliveryDates' " _
                & " style='display: " & IIf(intExShowDeliveryDates = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " colspan='" & IIf(Not blnShowCommercialInfo, 4, 8) & "' nowrap align='center' valign='middle' " _
                & " class='silver BorderTopSilver BorderRightSilver questext2 Bold XXSmall'>Delivery Dates</td>")
            ' -----------------------------------------------------------------------

            ' --- Extensions --------------------------------------------------------
            Response.Write("<td name='exHdrExtensions' id='exHdrExtensions' " _
                & " style='display: " & IIf(intExShowExtensions = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Extensions" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='silver BorderTopSilver AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td name='exHdrExtensions' id='exHdrExtensions' " _
                & " style='display: " & IIf(intExShowExtensions = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " colspan='3' nowrap align='center' valign='middle' " _
                & " class='silver BorderTopSilver BorderRightSilver questext2 Bold XXSmall'>Extensions</td>")
            ' -----------------------------------------------------------------------

            ' --- Commission --------------------------------------------------------
            If blnCommission Then
                Response.Write("<td name='exHdrCommission' id='exHdrCommission' " _
                    & " style='display: " & IIf(intExShowCommission = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                    & " width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Commission" & Chr(34) & ")' " & _
                    " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                    " class='silver BorderTopSilver AncHomePage'>&nbsp;x&nbsp;</td>")
                Response.Write("<td name='exHdrCommission' id='exHdrCommission' " _
                    & " style='display: " & IIf(intExShowCommission = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                    & " colspan='2' nowrap align='center' valign='middle' " _
                    & " class='silver BorderTopSilver BorderRightSilver questext2 Bold XXSmall'>Commission")
                Response.Write("&nbsp;<img style='CURSOR: pointer' alt='Get Commission %age' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif' onclick='javascript:GetCommissionPercentage()' />")
                Response.Write("</td>")
            End If
            ' -----------------------------------------------------------------------

            ' --- Voyage ------------------------------------------------------------
            Response.Write("<td name='exHdrVoyage' id='exHdrVoyage' " _
                & " style='display: " & IIf(intExShowVoyage = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Voyage" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='silver BorderTopSilver AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td name='exHdrVoyage' id='exHdrVoyage' " _
                & " style='display: " & IIf(intExShowVoyage = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " colspan='4' nowrap align='center' valign='middle' " _
                & " class='silver BorderTopSilver BorderRightSilver questext2 Bold XXSmall'>Voyage</td>")
            ' -----------------------------------------------------------------------

            Response.Write("<td rowspan='3' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold XXSmall'>Item<br />Reference</td>")

            ' --- PO T n A ----------------------------------------------------------
            Response.Write("<td name='exHdrPOTnA' id='exHdrPOTnA' " _
                & " style='display: " & IIf(intExShowPOTnA = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " width='1%' onclick='javascript:CloseTree(" & Chr(34) & "POTnA" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='silver BorderTopSilver AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td name='exHdrPOTnA' id='exHdrPOTnA' " _
                & " style='display: " & IIf(intExShowPOTnA = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " colspan='5' nowrap align='center' valign='middle' " _
                & " class='silver BorderTopSilver BorderRightSilver questext2 Bold XXSmall'>T n A</td>")
            ' -----------------------------------------------------------------------

            Response.Write("</tr>")

            ' ================== Row 2 ============================================================================================================
            Response.Write("<tr>")
            ' ---- Delivery Dates ---------------------------------------------------------
            strShowNoShowValue = "name ='exHdrDeliveryDates' id='exHdrDeliveryDates' " _
                & " style='display: " & IIf(intExShowDeliveryDates = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

            Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
            Response.Write("<input type='checkbox' id='chkAllDates' name='chkAllDates' " & IIf(blnEdit And dtPODtl.Rows.Count > 1, " onclick='OnChkDatesAll(0)' ", "disabled") & " value='1' />")
            Response.Write("</td>")

            Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "76~21~21", "76~31~21"))) & "</td>")
            Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "76~21~22", "76~31~22"))) & "</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "76~21~23", "76~31~23"))) & "</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "76~21~24", "76~31~24"))) & "</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>TnA<br />End</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "76~21~25", "76~31~25"))) & "</td>")
            Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "76~21~26", "76~31~26"))) & "</td>")
            Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "76~21~27", "76~31~27"))) & "</td>")
            ' -----------------------------------------------------------------------------

            ' ---- Extension --------------------------------------------------------------
            strShowNoShowValue = "name ='exHdrExtensions' id='exHdrExtensions' " _
                & " style='display: " & IIf(intExShowExtensions = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

            Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
            Response.Write("<input type='checkbox' id='chkAllExtension' name='chkAllExtension' " & IIf((blnExtend Or blnExtendMulti) And dtPODtl.Rows.Count > 1, " onclick='OnChkDatesAll(8)' ", "disabled") & " value='1' />")        ' onclick='OnChkUpdateAll()' 
            Response.Write("</td>")
            Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>#</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Delivery</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold XXSmall'>Ex-Factory</td>")
            ' -----------------------------------------------------------------------------

            ' ---- Commission -------------------------------------------------------------
            If blnCommission Then
                strShowNoShowValue = "name ='exHdrCommission' id='exHdrCommission' " _
                    & " style='display: " & IIf(intExShowCommission = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
                Response.Write("<input type='checkbox' id='chkAllCommission' name='chkAllCommission' " & IIf(blnCommission And dtPODtl.Rows.Count > 1, " onclick='OnChkPercentageAll(0)' ", "disabled") & " value='1' />")
                Response.Write("</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Customer</td>")
                Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold XXSmall'>Vendor</td>")
            End If
            ' -----------------------------------------------------------------------------

            ' ---- Voyage -----------------------------------------------------------------
            strShowNoShowValue = "name ='exHdrVoyage' id='exHdrVoyage' " _
                & " style='display: " & IIf(intExShowVoyage = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

            Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
            Response.Write("<input type='checkbox' id='chkAllVoyage' name='chkAllVoyage' " & IIf(blnEdit And dtPODtl.Rows.Count > 1, " onclick='OnChkAll(this.checked, document.Form1.chkVoyage)' ", "disabled") & " value='1' />")
            Response.Write("</td>")

            Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Ship<br />Via</td>")
            Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Port of<br />Loading</td>")
            Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Port of<br />Discharge</td>")
            Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold XXSmall'>Final<br />Desitinition</td>")
            ' -----------------------------------------------------------------------------

            ' ---- T n A ------------------------------------------------------------------
            strShowNoShowValue = "name ='exHdrPOTnA' id='exHdrPOTnA' " _
                & " style='display: " & IIf(intExShowPOTnA = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

            Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Item<br />Code</td>")
            Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Item<br />Description</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Generate</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Add Activity</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>Revise</td>")
            Response.Write("<td " & strShowNoShowValue & " rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold XXSmall'>End<Br />Date</td>")
            ' -----------------------------------------------------------------------------

            Response.Write("</tr>")

            ' ================== Row 3 ============================================================================================================
            Response.Write("<tr>")
            ' ---- Delivery Dates ---------------------------------------------------------
            strShowNoShowValue = "name ='exHdrDeliveryDates' id='exHdrDeliveryDates' " _
                & " style='display: " & IIf(intExShowDeliveryDates = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

            Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
            If blnEdit Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtHDeliveryDt", "hdHDeliveryDt", "", , , , , , "SetHdrDate(" & Chr(34) & "HDeliveryDt" & Chr(34) & ", " & Chr(34) & "DeliveryDt" & Chr(34) & ", 0)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' id='hdHDeliveryDt2' name='hdHDeliveryDt2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
            If blnEdit Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtHConfirmDelDt", "hdHConfirmDelDt", "", , , , , , "SetHdrDate(" & Chr(34) & "HConfirmDelDt" & Chr(34) & ", " & Chr(34) & "ConfirmDelDt" & Chr(34) & ", 1)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' id='hdHConfirmDelDt2' name='hdHConfirmDelDt2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
            If blnEdit Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtHShipTargetDt", "hdHShipTargetDt", "", , , , , , "SetHdrDate(" & Chr(34) & "HShipTargetDt" & Chr(34) & ", " & Chr(34) & "ShipTargetDt" & Chr(34) & ", 6)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' id='hdHShipTargetDt2' name='hdHShipTargetDt2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
            If blnEdit Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtHExFactory", "hdHExFactory", "", , , , , , "SetHdrDate(" & Chr(34) & "HExFactory" & Chr(34) & ", " & Chr(34) & "ExFactory" & Chr(34) & ", 2)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' id='hdHExFactory2' name='hdHExFactory2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
            If blnEdit Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtHETDDate", "hdHETDDate", "", , , , , , "SetHdrDate(" & Chr(34) & "HETDDate" & Chr(34) & ", " & Chr(34) & "ETDDate" & Chr(34) & ", 3)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' id='hdHETDDate2' name='hdHETDDate2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
            If blnEdit Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtHInDCDate", "hdHInDCDate", "", , , , , , "SetHdrDate(" & Chr(34) & "HInDCDate" & Chr(34) & ", " & Chr(34) & "InDCDate" & Chr(34) & ", 4)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' id='hdHInDCDate2' name='hdHInDCDate2' value='' />")
            Else
                Response.Write("&nbsp;")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " nowrap align='center' valign='middle' class='silver BorderRightSilver questext2 Bold XXSmall'>")
            If blnEdit Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtHInStoreDate", "hdHInStoreDate", "", , , , , , "SetHdrDate(" & Chr(34) & "HInStoreDate" & Chr(34) & ", " & Chr(34) & "InStoreDate" & Chr(34) & ", 5)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' id='hdHInStoreDate2' name='hdHInStoreDate2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("&nbsp;</td>")
            ' -----------------------------------------------------------------------------

            ' ---- Extensions -------------------------------------------------------------
            strShowNoShowValue = "name ='exHdrExtensions' id='exHdrExtensions' " _
                & " style='display: " & IIf(intExShowExtensions = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
            If blnEdit Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtHExtendedDt", "hdHExtendedDt", "", , , , , , "SetHdrDate(" & Chr(34) & "HExtendedDt" & Chr(34) & ", " & Chr(34) & "ExtendedDt" & Chr(34) & ", 8)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' id='hdHExtendedDt2' name='hdHExtendedDt2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightSilver questext2 Bold XXSmall'>")
            If blnEdit Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtHExExFactoryDt", "hdHExExFactoryDt", "", , , , , , "SetHdrDate(" & Chr(34) & "HExExFactoryDt" & Chr(34) & "," & Chr(34) & "ExExFactoryDt" & Chr(34) & ", 9)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' id='hdHExExFactoryDt2' name='hdHExExFactoryDt2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("&nbsp;</td>")
            ' -----------------------------------------------------------------------------

            ' ---- Commission -------------------------------------------------------------
            Dim sCboCusCom As String = ""
            Dim cboCount As Integer


            If blnCommission Then
                strShowNoShowValue = "name ='exHdrCommission' id='exHdrCommission' " _
                    & " style='display: " & IIf(intExShowCommission = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                If blnChangeCommType Then
                    sCboCusCom = FrontObject.BuildHTMLCombo("~|%~0|Amt~1", "CboHCAmtType", "", "ResetCommissionType(true)", cboCount, , "45px")
                End If
                Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightWhite questext2 Bold XXSmall'>")
                Response.Write(sCboCusCom)
                Response.Write("<input type='text' id='txtHCommissionCustomerPage' name='txtHCommissionCustomerPage' class='InputBorder questext2 silver' style='width:60px;text-align:right' value='' maxlength=10 onblur='SetHdrPercentage(document.Form1.txtHCommissionCustomerPage, document.Form1.txtCommissionCustomerPage, 0," & Chr(34) & "CboHCAmtType" & Chr(34) & ")' />")
                Response.Write("</td>")

                Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderRightSilver questext2 Bold XXSmall'>")
                If blnChangeCommType Then
                    sCboCusCom = FrontObject.BuildHTMLCombo("~|%~0|Amt~1", "CboHVAmtType", "", "ResetCommissionType(true)", cboCount, , "45px")
                End If
                Response.Write(sCboCusCom)
                Response.Write("<input type='text' id='txtHCommissionVendorPage' name='txtHCommissionVendorPage' class='InputBorder questext2 silver' style='width:60px;text-align:right' value='' maxlength=10 onblur='SetHdrPercentage(document.Form1.txtHCommissionVendorPage, document.Form1.txtCommissionVendorPage, 1," & Chr(34) & "CboHVAmtType" & Chr(34) & ")' />")
                Response.Write("</td>")
            End If
            ' -----------------------------------------------------------------------------

            ' ---- Voyage -----------------------------------------------------------------
            ' -----------------------------------------------------------------------------

            ' ---- T n A ------------------------------------------------------------------
            strShowNoShowValue = "name ='exHdrPOTnA' id='exHdrPOTnA' " _
                & " style='display: " & IIf(intExShowPOTnA = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
            Response.Write("<input type='checkbox' id='chkAllTnA' name='chkAllTnA' " & IIf(blnCanPlanTnA And dtPODtl.Rows.Count > 1, " onclick='OnChkAll(this.checked, document.Form1.chkTnA)' ", "disabled") & " value='1' />")
            Response.Write("</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
            Response.Write("<input type='checkbox' id='chkAllAddActivity' name='chkAllAddActivity' " & IIf(blnCanPlanTnA And dtPODtl.Rows.Count > 1, " onclick='OnChkAll(this.checked, document.Form1.chkAddActivity)' ", "disabled") & " value='1' />")
            Response.Write("</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall'>")
            Response.Write("<input type='checkbox' name='chkAllReviseTnA' " & IIf(blnCanPlanTnA And dtPODtl.Rows.Count > 1, " onclick='OnChkAll(this.checked, document.Form1.chkReviseTnA)' ", "disabled") & " value='1' />")
            Response.Write("</td>")
            ' -----------------------------------------------------------------------------

            Response.Write("</tr>")
            ' =====================================================================================================================================

            Dim i, j, intTnAStatus, intDatesUpCount, intVoyageUpCount, intExtendUpCount, intTnAUpCount, intReviseTnAUpCount, intAddActivityUpCount As Integer
            Dim blnCanEditDates, blnIsTnAOwner As Boolean
            Dim strSql, strSetID, strTnAMsg, strToolTip, strValue, strValue2 As String
            Dim dtItemDtl As DataTable

            strSetID = "" : intDatesUpCount = 0 : intVoyageUpCount = 0 : intExtendUpCount = 0 : intTnAUpCount = 0 : intReviseTnAUpCount = 0 : intAddActivityUpCount = 0
            For i = 0 To dtPODtl.Rows.Count - 1

                ' ----- Init Variables --------------------------------------------
                blnCanEditDates = blnEdit And Val(dtContextInfo.Rows(0).Item("Status")) <= 20 And Val(dtPODtl.Rows(i).Item("Status")) <= 20
                blnCanEditVoyage = blnEdit And Val(dtContextInfo.Rows(0).Item("Status")) <= 20 And Val(dtPODtl.Rows(i).Item("Status")) <= 20
                blnCanEditExtend = (blnExtendMulti Or (IsDBNull(dtPODtl.Rows(i).Item("ExtendedDt")) And blnExtend)) _
                    And Not IsDBNull(dtPODtl.Rows(i).Item("ConfirmDelDt")) _
                    And Not IsDBNull(dtPODtl.Rows(i).Item("MaxTnAEndDt")) _
                    And Val(dtContextInfo.Rows(0).Item("Status")) <= 20 And Val(dtPODtl.Rows(i).Item("Status")) <= 20

                If blnCanEditDates Then intDatesUpCount += 1
                If blnCanEditVoyage Then intVoyageUpCount += 1
                If blnCanEditExtend Then intExtendUpCount += 1
                ' -----------------------------------------------------------------

                ' ----- Load PO Item Details --------------------------------------
                strSql = " Select POItemDtl.pRowID As POItemDtlRowID, " & _
                    " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(DtlItm.ItemDescr,'') As ItemDescr, " & _
                    " ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) as TnAID, " & _
                    " ISNULL(TnA.ProdRoute,'') As ProdRoute, " & _
                    " ISNULL(POItemDtl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
                    " ISNULL(DtlItm.ProdID,'') As ProductID, POHdr.Status as POStatus, POItemHdr.Status As POItemStatus, " & _
                    " ISNULL(POHdr.MRTeam,'') as MRTeam, ISNULL(POHdr.QRID,'') as QRID, ISNULL(POHdr.LRID,'') as LRID, ISNULL(POHdr.QPAID,'') as QPAID, " & _
                    " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                    " " & _
                    " (Select Count(*) From POTnA actTnA " & _
                    "           Where actTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                    "                   And actTnA.ActualDt is not Null And actTnA.recEnable = 1) As TnAActualDone," & _
                    " (Select Count(*) From POTnA comTnA " & _
                    "           Inner Join Comment c on c.ContextType='41' And c.ContextID = comTnA.pRowID " & _
                    "           Where comTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasComments, " & _
                    " (Select Count(*) From POTnA comTnA " & _
                    "           Inner Join Enclosures c on c.ContextType='41' And c.ContextID = comTnA.pRowID " & _
                    "           Where comTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasEnclosures, " & _
                    " (Select Count(*) From QRPOItemDtl qrDtl " & _
                    "           Where qrDtl.POItemDtlRowID = POItemDtl.pRowID) As QRPlanned, " & _
                    " (Select Count(*) From POTnA testTnA " & _
                    "           Inner Join POTnATesting t on t.POTnARowID = testTnA.pRowID " & _
                    "           Where testTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasTests, " & _
                    " (Select Count(*) From POTnA subTnA " & _
                    "           Inner Join POTnASubActDtl t on t.POTnAID = subTnA.pRowID " & _
                    "           Where subTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasSubActLog, " & _
                    " (Select Count(*) From POTnA chkTnA " & _
                    "           Inner Join POTnACheckList t on t.POTnAID = chkTnA.pRowID " & _
                    "           Where chkTnA.POItemDtlRowID = POItemDtl.pRowID) As TnAHasCheckList, " & _
                    " (Select Count(*) From POTnA prodTnA " & _
                    "           Where prodTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                    "                   And prodTnA.ProdQty > 0 And prodTnA.recEnable = 1) As TnAHaveProdLog," & _
                    " " & _
                    " POItemDtl.StartDt, POItemDtl.EndDt, " & _
                    " ISNULL(dbo.GetPOTnAMessage(POItemDtl.pRowID, 0),'') As POTnAMessage " & _
                    " From POItemDtl " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "       Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                    " Left Join ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID  " & _
                    "       Left Join GenMst gdProd On gdProd.pGenRowID = DtlItm.ProdID And gdProd.GenID ='035' " & _
                    " Left join GenMst gdColor On gdColor.pGenRowID = POItemDtl.ColorID And gdColor.GenID = '010' " & _
                    " Left outer join TnAMasterRoute TnA On TnA.pRowID = ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,gdProd.ChrVal2)) " & _
                    " Where POItemDtl.POItemHdrID = '" & Trim(dtPODtl.Rows(i).Item("POItemHdrRowID")) & "' " & _
                    " Order by POItemDtl.pRowID "
                Dataset = CommonFxn.GetData(strSql)
                dtItemDtl = Dataset.Tables(0)
                ' -----------------------------------------------------------------

                For j = 0 To dtItemDtl.Rows.Count - 1

                    Response.Write("<tr>")
                    If dtPODtl.Rows(i).Item("POItemHdrRowID") <> strSetID Then
                        ' Sr. No.
                        Response.Write("<td rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='right' nowrap valign='top' class='BorderLeftSilver BorderRight BorderBottom questext2'>")
                        Response.Write("" & Format(i + 1, "0") & ".")
                        Response.Write("&nbsp;</td>")

                        ' Hot Status
                        Response.Write("<td rowspan='" & dtItemDtl.Rows.Count & "' width='1%' align='left' valign='top' class='BorderBottom questext2'>")
                        Response.Write("<img style='CURSOR: pointer' alt='Set Item Visibility' " _
                         & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtPODtl.Rows(i).Item("HotStatus"))) & "' " _
                         & " " & IIf(intMode > 0, "onclick='TogglePOItemVisibility(this," & Chr(34) & Trim(dtPODtl.Rows(i).Item("POItemHdrRowID")) & Chr(34) & ", " & Val(CommonFxn.GetValidationValue(10)) & ")' ", "") & " " _
                         & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")

                        Response.Write("</td>")

                        ' PO Item Status
                        Response.Write("<td rowspan='" & dtItemDtl.Rows.Count & "' width='1%' align='left' valign='top' class='BorderBottom questext2'>")
                        strValue = ""
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            If dtPODtl.Rows(i).Item("Status") > 0 Then
                                strValue = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(i).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                                strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(i).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                                Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                            Else
                                Response.Write("&nbsp;")
                            End If

                        End If
                        Response.Write("</td>")

                        ' Customer item Ref
                        Response.Write("<td rowspan='" & dtItemDtl.Rows.Count & "' width='22%' align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtPODtl.Rows(i).Item("POID") & Chr(34) & "," & Chr(34) & dtPODtl.Rows(i).Item("POItemHdrRowID") & Chr(34) & ")' class='questext2'>")
                        strValue = IIf(Val(strPOTypeID) > 50, Trim(dtPODtl.Rows(i).Item("VendorItemRef")), Trim(dtPODtl.Rows(i).Item("CustomerItemRef")))
                        If Trim(strValue) = "" And Trim(dtPODtl.Rows(i).Item("ItemNo")) <> "" Then
                            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                strValue = Trim(dtPODtl.Rows(i).Item("ItemNo"))
                            Else
                                strValue = FrontObject.removeZeros(dtPODtl.Rows(i).Item("ItemNo"), 2)
                            End If
                        End If
                        If Trim(strValue) <> "" And Trim(dtPODtl.Rows(i).Item("ColorDescr")) <> "" Then strValue &= " (" & Trim(dtPODtl.Rows(i).Item("ColorDescr")) & ")"
                        If Trim(strValue) = "" Then strValue = Trim(dtPODtl.Rows(i).Item("ItemSet"))
                        Response.Write("" & strValue & "</a>&nbsp;</td>")

                        ' Item No
                        Response.Write("<td rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtPODtl.Rows(i).Item("POID") & Chr(34) & "," & Chr(34) & dtPODtl.Rows(i).Item("POItemHdrRowID") & Chr(34) & ")' class='questext2'>")
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            Response.Write("" & IIf(Trim(dtPODtl.Rows(i).Item("ItemNo")) <> "", Trim(dtPODtl.Rows(i).Item("ItemNo")) & IIf(Trim(dtPODtl.Rows(i).Item("ColorDescr")) = "", "", " (" & Trim(dtPODtl.Rows(i).Item("ColorDescr")) & ")"), Trim(dtPODtl.Rows(i).Item("ItemSet"))) & "")
                        Else
                            Response.Write("" & IIf(Trim(dtPODtl.Rows(i).Item("ItemNo")) <> "", FrontObject.removeZeros(dtPODtl.Rows(i).Item("ItemNo"), 2) & IIf(Trim(dtPODtl.Rows(i).Item("ColorDescr")) = "", "", " (" & Trim(dtPODtl.Rows(i).Item("ColorDescr")) & ")"), Trim(dtPODtl.Rows(i).Item("ItemSet"))) & "")
                        End If
                        Response.Write("</a>&nbsp;</td>")

                        ' Item Description
                        Response.Write("<td rowspan='" & dtItemDtl.Rows.Count & "' width='40%' align='left' valign='top' class='BorderRightSilver BorderBottom questext2'>")
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtPODtl.Rows(i).Item("POID") & Chr(34) & "," & Chr(34) & dtPODtl.Rows(i).Item("POItemHdrRowID") & Chr(34) & ")' class='questext2'>")
                        Response.Write("" & IIf(Trim(dtPODtl.Rows(i).Item("CustomerItemDescr")) <> "", Trim(dtPODtl.Rows(i).Item("CustomerItemDescr")), Trim(dtPODtl.Rows(i).Item("ItemDescr"))) & "")
                        Response.Write("</a>&nbsp;</td>")


                        strShowNoShowValue = "name ='exHdrDeliveryDates' id='exHdrDeliveryDates' " _
                            & " style='display: " & IIf(intExShowDeliveryDates = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                        ' Select Dates
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<input type=checkbox id=chkDate name=chkDate value='" & Trim(dtPODtl.Rows(i).Item("POItemHdrRowID")) & "' " & IIf(blnCanEditDates, " onclick='javascript:OnChkDates(" & i & ",0)' ", " disabled ") & " />")
                        Response.Write("<input type='hidden' name='hdPOReceiptDt' id='hdPOReceiptDt' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ReciptDate")) & "' />")
                        Response.Write("<input type='hidden' name='hdShipTermDays' id='hdShipTermDays' value='" & Format(dtPODtl.Rows(i).Item("ShipTermDays"), "0") & "' />")
                        Response.Write("<input type='hidden' name='hdPaddingDays' id='hdPaddingDays' value='" & Format(dtPODtl.Rows(i).Item("PaddingDays"), "0") & "' />")
                        Response.Write("</td>")

                        ' Delivery Date
                        Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtDeliveryDt_" & i, "hdDeliveryDt", CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("DeliveryDt")), , blnCanEditDates, True, i, , "checkDeliveryDt(" & i & ")"))
                        Response.Write("<input type='hidden' id='hdDeliveryDt2' name='hdDeliveryDt2' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("DeliveryDt")) & "' />")
                        Response.Write("</td>")

                        ' Confirm Delivery Date
                        Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtConfirmDelDt_" & i, "hdConfirmDelDt", CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ConfirmDelDt")), , blnCanEditDates And IsDBNull(dtPODtl.Rows(i).Item("ExtendedDt")), True, i, , "checkConfirmDelDt(" & i & ")"))
                        Response.Write("<input type='hidden' id='hdConfirmDelDt2' name='hdConfirmDelDt2' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ConfirmDelDt")) & "' />")
                        Response.Write("</td>")

                        'Shipment Target Date
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtShipTargetDt_" & i, "hdShipTargetDt", CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ShipTargetDt")), , blnCanEditDates, True, i, , "checkShipTargetDt(" & i & ")"))
                        Response.Write("<input type='hidden' id='hdShipTargetDt2' name='hdShipTargetDt2' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ShipTargetDt")) & "' />")
                        Response.Write("</td>")

                        ' Ex-Factory Date
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtExFactory_" & i, "hdExFactory", CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ExFactory")), , blnCanEditDates And IsDBNull(dtPODtl.Rows(i).Item("ExtendedDt")), , i))
                        Response.Write("<input type='hidden' id='hdExFactory2' name='hdExFactory2' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ExFactory")) & "' />")
                        Response.Write("</td>")

                        ' TnA End Date
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtMaxTnAEndDt_" & i, "hdMaxTnAEndDt", CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("MaxTnAEndDt")), , False))
                        'Response.Write("<input type='text' name='txtMaxTnAEndDt' id='txtMaxTnAEndDt' disabled readonly value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("MaxTnAEndDt"), intDtFormat) & "' class='InputNoBorder questext2' style='Width:75px' />")
                        Response.Write("</td>")

                        ' ETD Date
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtETDDate_" & i, "hdETDDate", CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ETD")), , blnCanEditDates, True, i, , "checkPOETDDate(" & i & ")"))
                        Response.Write("<input type='hidden' id='hdETDDate2' name='hdETDDate2' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ETD")) & "' />")
                        Response.Write("</td>")

                        ' In-DC Date
                        Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtInDCDate_" & i, "hdInDCDate", CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("InDCDate")), , blnCanEditDates, , i))
                        Response.Write("<input type='hidden' id='hdInDCDate2' name='hdInDCDate2' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("InDCDate")) & "' />")
                        Response.Write("</td>")

                        ' In-Store Date
                        Response.Write("<td " & IIf(Not blnShowCommercialInfo, "style='display:none;'", strShowNoShowValue) & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRightSilver BorderBottom questext2'>")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtInStoreDate_" & i, "hdInStoreDate", CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("InStoreDate")), , blnCanEditDates, , i))
                        Response.Write("<input type='hidden' id='hdInStoreDate2' name='hdInStoreDate2' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("InStoreDate")) & "' />")
                        Response.Write("</td>")

                        strShowNoShowValue = "name='exHdrExtensions' id='exHdrExtensions' " _
                            & " style='display: " & IIf(intExShowExtensions = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                        ' Select Extension
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<input type=checkbox id=chkExtension name=chkExtension value='" & Trim(dtPODtl.Rows(i).Item("POItemHdrRowID")) & "' " & IIf(blnCanEditExtend, " onclick='javascript:OnChkDates(" & i & ",8)' ", " disabled ") & " />")
                        Response.Write("<input type='hidden' name='hdLatestDelDt' id='hdLatestDelDt' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("LatestDelDt")) & "' />")
                        Response.Write("<input type='hidden' name='hdMaxExtendedDt' id='hdMaxExtendedDt' value='" & CommonFxn.DateCheck.DateToString(IIf(dtPODtl.Rows(i).Item("MaxExtendedDt") < dtPODtl.Rows(i).Item("LatestDelDt"), dtPODtl.Rows(i).Item("LatestDelDt"), dtPODtl.Rows(i).Item("MaxExtendedDt"))) & "' />")
                        Response.Write("</td>")

                        ' Extentions taken
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        If dtPODtl.Rows(i).Item("NoOfExtension") > 0 Then Response.Write("<a href='javascript:CallForm(" & Chr(34) & "EXDLY" & Chr(34) & "," & Chr(34) & dtPODtl.Rows(i).Item("POItemHdrRowID") & Chr(34) & "," & Chr(34) & Chr(34) & ")' class='questext2'>")
                        Response.Write("" & IIf(dtPODtl.Rows(i).Item("NoOfExtension") > 0, FrontObject.ConvertInt2String(dtPODtl.Rows(i).Item("NoOfExtension")), "&nbsp;") & "")
                        Response.Write("</a></td>")

                        ' Extended Delivery Date
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtExtendedDt_" & i, "hdExtendedDt", CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ExtendedDt")), , blnCanEditExtend, , i, , "checkExtendedDt(" & i & ")"))
                        Response.Write("<input type='hidden' id='hdExtendedDt2' name='hdExtendedDt2' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ExtendedDt")) & "' />")
                        Response.Write("</td>")

                        ' Extended Ex-Factory Date
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRightSilver BorderBottom questext2'>")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtExExFactoryDt_" & i, "hdExExFactoryDt", CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ExFactory")), , blnCanEditExtend, , i, , "checkExExFactory(" & i & ")"))
                        Response.Write("<input type='hidden' id='hdExExFactoryDt2' name='hdExExFactoryDt2' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ExFactory")) & "' />")
                        Response.Write("</td>")

                        ' ---- Commission -------------------------------------------------------------
                        If blnCommission Then
                            strShowNoShowValue = "name='exHdrCommission' id='exHdrCommission' " _
                                & " style='display: " & IIf(intExShowCommission = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                            ' Select Commission
                            Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom'>")
                            Response.Write("<input type=checkbox id=chkCommission name=chkCommission value='" & Trim(dtPODtl.Rows(i).Item("POItemHdrRowID")) & "' onclick='javascript:OnChkPercentage(" & i & ",0)' />")
                            Response.Write("<input type='hidden' name='hdCommCustomerID' id='hdCommCustomerID' value='" & Trim(dtPODtl.Rows(i).Item("CustomerID")) & "' />")
                            Response.Write("<input type='hidden' name='hdCommVendorID' id='hdCommVendorID' value='" & Trim(dtPODtl.Rows(i).Item("VendorID")) & "' />")
                            Response.Write("<input type='hidden' name='hdCommDeptID' id='hdCommDeptID' value='" & Trim(dtPODtl.Rows(i).Item("DeptID")) & "' />")
                            Response.Write("<input type='hidden' name='hdCommProductID' id='hdCommProductID' value='" & IIf(Trim(dtPODtl.Rows(i).Item("ProductID")) <> "", Trim(dtPODtl.Rows(i).Item("ProductID")), Trim(dtItemDtl.Rows(j).Item("ProductID"))) & "' />")
                            Response.Write("</td>")

                            ' Customer Commission                          
                            sCboCusCom = FrontObject.BuildHTMLCombo("%~0|Amt~1", "CboCAmtType", dtPODtl.Rows(i).Item("CustomerComAmtType"), "ResetCommissionType()", cboCount, , "45px")

                            Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                            Response.Write("<input type='hidden' id='hdCboCAmtType' name='hdCboCAmtType' value='" & Val(dtPODtl.Rows(i).Item("CustomerComAmtType")) & "'/>")
                            Response.Write("<input type='text' name='txtCommissionCustomerPage' id='txtCommissionCustomerPage' disabled onblur='validateCommission(" & i & "," & Chr(34) & "C" & Chr(34) & ",this)' value='" & Format(dtPODtl.Rows(i).Item("CommissionCustomerPage"), "0.00") & "' class='InputNoBorder questext2' style='Width:60px;Text-Align:right' />&nbsp;" & _
                                           IIf(blnChangeCommType, sCboCusCom, "<span id='CommCType' name='CommCType'>" & IIf(Val(dtPODtl.Rows(i).Item("CustomerComAmtType")) > 0, "Amt", "%") & "</span>") & "")
                            Response.Write("</td>")

                            ' Vendor Commission
                            Dim sCboVenCom As String
                            sCboVenCom = FrontObject.BuildHTMLCombo("%~0|Amt~1", "CboVAmtType", dtPODtl.Rows(i).Item("VendorComAmtType"), "ResetCommissionType()", cboCount, , "45px")

                            Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRightSilver BorderBottom questext2'>")
                            Response.Write("<input type='hidden' id='hdCboVAmtType' name='hdCboVAmtType' value='" & Val(dtPODtl.Rows(i).Item("VendorComAmtType")) & "'/>")
                            Response.Write("<input type='text' name='txtCommissionVendorPage' id='txtCommissionVendorPage' disabled onblur='validateCommission(" & i & "," & Chr(34) & "V" & Chr(34) & ",this)' value='" & Format(dtPODtl.Rows(i).Item("CommissionVendorPage"), "0.00") & "' class='InputNoBorder questext2' style='Width:60px;Text-Align:right' />&nbsp;" & _
                                            IIf(blnChangeCommType, sCboVenCom, "<span id='VenCType' name='VenCType'>" & IIf(Val(dtPODtl.Rows(i).Item("VendorComAmtType")) > 0, "Amt", "%") & "</span>") & "")
                            Response.Write("</td>")
                        End If
                        ' -----------------------------------------------------------------------------

                        strShowNoShowValue = "name='exHdrVoyage' id='exHdrVoyage' " _
                            & " style='display: " & IIf(intExShowVoyage = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                        ' Select Voyage
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<input type=checkbox id=chkVoyage name=chkVoyage value='" & Trim(dtPODtl.Rows(i).Item("POItemHdrRowID")) & "' " & IIf(blnCanEditVoyage, "", " disabled ") & " />")
                        Response.Write("</td>")

                        ' Ship Via
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write("" & Trim(dtPODtl.Rows(i).Item("ShipMode")) & "")
                        Response.Write("&nbsp;</td>")

                        ' Port of Loading
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write("" & Trim(dtPODtl.Rows(i).Item("PortofLoading")) & "")
                        Response.Write("&nbsp;</td>")

                        ' Port of Discharge
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom questext2'>")
                        Response.Write("" & Trim(dtPODtl.Rows(i).Item("PortofDischarge")) & "")
                        Response.Write("&nbsp;</td>")

                        ' Final Destination
                        Response.Write("<td " & strShowNoShowValue & " rowspan='" & dtItemDtl.Rows.Count & "' width='2%' align='center' nowrap valign='top' class='BorderRightSilver BorderBottom questext2'>")
                        Response.Write("" & Trim(dtPODtl.Rows(i).Item("Destination")) & "")
                        Response.Write("&nbsp;</td>")

                        ' Item Ref
                        Response.Write("<td rowspan='" & dtItemDtl.Rows.Count & "' width='22%' align='left' valign='top' class='BorderRightSilver BorderBottom questext2'>")
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtPODtl.Rows(i).Item("POID") & Chr(34) & "," & Chr(34) & dtPODtl.Rows(i).Item("POItemHdrRowID") & Chr(34) & ")' class='questext2'>")
                        strValue = IIf(Val(strPOTypeID) > 50, Trim(dtPODtl.Rows(i).Item("VendorItemRef")), Trim(dtPODtl.Rows(i).Item("CustomerItemRef")))
                        If Trim(strValue) = "" And Trim(dtPODtl.Rows(i).Item("ItemNo")) <> "" Then
                            strValue = FrontObject.removeZeros(dtPODtl.Rows(i).Item("ItemNo"), 2)
                        End If
                        If Trim(strValue) <> "" And Trim(dtPODtl.Rows(i).Item("ColorDescr")) <> "" Then strValue &= " (" & Trim(dtPODtl.Rows(i).Item("ColorDescr")) & ")"
                        If Trim(strValue) = "" Then strValue = Trim(dtPODtl.Rows(i).Item("ItemSet"))
                        Response.Write(strValue & "</a>&nbsp;</td>")
                    End If

                    ' ------ Build TnA Status ---------------------------------------------------
                    intTnAStatus = 0 : strTnAMsg = "" : strToolTip = ""
                    strTnAMsg = Trim(dtItemDtl.Rows(j).Item("POTnAMessage"))
                    If Trim(strTnAMsg) <> "" Then
                        intTnAStatus = -1
                    ElseIf dtItemDtl.Rows(j).Item("TnAActualDone") > 0 Or dtItemDtl.Rows(j).Item("TnAHasComments") > 0 Or dtItemDtl.Rows(j).Item("TnAHasEnclosures") > 0 _
                            Or dtItemDtl.Rows(j).Item("TnAHasTests") > 0 Or dtItemDtl.Rows(j).Item("QRPlanned") > 0 _
                            Or dtItemDtl.Rows(j).Item("TnAHasSubActLog") > 0 Or dtItemDtl.Rows(j).Item("TnAHasCheckList") > 0 _
                            Or dtItemDtl.Rows(j).Item("TnAHaveProdLog") > 0 Then
                        If dtItemDtl.Rows(j).Item("TnAActualDone") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "actual date(s)"
                        If dtItemDtl.Rows(j).Item("TnAHasComments") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "comments"
                        If dtItemDtl.Rows(j).Item("TnAHasEnclosures") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "enclosures"
                        If dtItemDtl.Rows(j).Item("TnAHasTests") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "test reports"
                        If dtItemDtl.Rows(j).Item("QRPlanned") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "inspections planned"
                        If dtItemDtl.Rows(j).Item("TnAHasSubActLog") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "sub-activites"
                        If dtItemDtl.Rows(j).Item("TnAHasCheckList") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "check-list"
                        If dtItemDtl.Rows(j).Item("TnAHaveProdLog") > 0 Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "production log"
                        strTnAMsg = "TnA has " & strTnAMsg
                        intTnAStatus = 1
                    End If

                    blnIsTnAOwner = dtContextInfo.Rows(0).Item("IsTnAOwner") > 0 _
                        And Val(dtContextInfo.Rows(0).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0) _
                        And Val(dtPODtl.Rows(i).Item("Status")) = 0
                    blnCanTnA = blnCanPlanTnA And blnIsTnAOwner And intTnAStatus = 0
                    If blnCanTnA And (Val(dtItemDtl.Rows(j).Item("POStatus")) = 20 Or dtItemDtl.Rows(j).Item("POItemStatus") = 20) Then
                        blnCanTnA = Not IsDBNull(dtItemDtl.Rows(j).Item("EndDt"))
                    End If
                    blnCanReviseTnA = blnCanPlanTnA And blnIsTnAOwner And intTnAStatus > 0
                    blnCanAddActivity = blnCanPlanTnA And blnIsTnAOwner _
                        And intTnAStatus >= 0 And Not IsDBNull(dtItemDtl.Rows(j).Item("EndDt"))

                    If blnCanTnA Then intTnAUpCount += 1
                    If blnCanReviseTnA Then intReviseTnAUpCount += 1
                    If blnCanAddActivity Then intAddActivityUpCount += 1
                    ' ---------------------------------------------------------------------------
                    strToolTip = ""
                    If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                        If Trim(dtItemDtl.Rows(j).Item("ProdRoute")) <> "" Then
                            strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", "<br />") & "Production Route: <b>" & Trim(Replace(dtItemDtl.Rows(j).Item("ProdRoute"), "'", "&#39;")) & "</b>"
                        End If
                        strToolTip = "title='header=[" & FrontObject.removeZeros(dtItemDtl.Rows(j).Item("ItemNo"), 2) & IIf(intTnAStatus < 0, " - MISSING", IIf(intTnAStatus > 0, " - WORK HAS STARTED", "")) & "] " _
                            & "body=[" & strTnAMsg & "]'"
                    End If

                    strShowNoShowValue = "name='exHdrPOTnA' id='exHdrPOTnA' " _
                    & " style='display: " & IIf(intExShowPOTnA = FrontCommon.FormContentShow.NoShow, "none", "") & "' "

                    ' Item Code
                    Response.Write("<td " & strShowNoShowValue & " " & strToolTip & " width='22%' align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                    Response.Write("" & FrontObject.removeZeros(dtItemDtl.Rows(j).Item("ItemNo"), 2) & IIf(Trim(dtItemDtl.Rows(j).Item("ColorDescr")) = "", "", " (" & Trim(dtItemDtl.Rows(j).Item("ColorDescr")) & ")") & "")
                    Response.Write("&nbsp;</td>")

                    ' Item Description
                    Response.Write("<td " & strShowNoShowValue & " " & strToolTip & " width='22%' align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                    Response.Write("" & Trim(dtItemDtl.Rows(j).Item("ItemDescr")) & "")
                    Response.Write("&nbsp;</td>")

                    ' Select TnA
                    Response.Write("<td " & strShowNoShowValue & " width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom'>")
                    Response.Write("<input type=checkbox id=chkTnA name=chkTnA value='" & Trim(dtItemDtl.Rows(j).Item("POItemDtlRowID")) & "' " & IIf(blnCanTnA, "", " disabled ") & " />")
                    Response.Write("</td>")

                    ' Select Add Activity in TnA
                    Response.Write("<td " & strShowNoShowValue & " width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom'>")
                    Response.Write("<input type=checkbox id=chkAddActivity name=chkAddActivity value='" & Trim(dtItemDtl.Rows(j).Item("POItemDtlRowID")) & "' " & IIf(blnCanAddActivity, "", " disabled ") & " />")
                    Response.Write("</td>")

                    ' Select Revise TnA
                    Response.Write("<td " & strShowNoShowValue & " width='2%' align='center' nowrap valign='top' class='BorderRight BorderBottom'>")
                    Response.Write("<input type=checkbox id=chkReviseTnA name=chkReviseTnA value='" & Trim(dtItemDtl.Rows(j).Item("POItemDtlRowID")) & "' " & IIf(blnCanReviseTnA, "", " disabled ") & " />")
                    Response.Write("<input type='hidden' name='hdCurrentEndDt' id='hdCurrentEndDt' value='" & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("EndDt")) & "' />")
                    Response.Write("<input type='hidden' name='hdTnALatestDelDt' id='hdTnALatestDelDt' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("LatestDelDt")) & "' />")
                    Response.Write("<input type='hidden' name='hdTnAPOETDDt' id='hdTnAPOETDDt' value='" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(i).Item("ETD")) & "' />")
                    Response.Write("</td>")

                    ' TnA End Date
                    Response.Write("<td " & strShowNoShowValue & " " & strToolTip & " width='2%' align='center' nowrap valign='top' class='BorderRightSilver BorderBottom questext2'>")
                    strValue = ""
                    If Not IsDBNull(dtItemDtl.Rows(j).Item("EndDt")) Then
                        strValue = "onclick='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & "," & Chr(34) & dtItemDtl.Rows(j).Item("POItemDtlRowID") & Chr(34) & "," & Chr(34) & Chr(34) & ")' style='cursor: pointer' "
                    End If
                    Response.Write("<input type='text' name='txtCurrentEndDt' id='txtCurrentEndDt' readonly value='" & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("EndDt")) & "' class='InputNoBorder questext2' style='Width:75px' " & strValue & " />")
                    Response.Write("&nbsp;</td>")

                    Response.Write("</tr>")

                    strSetID = dtPODtl.Rows(i).Item("POItemHdrRowID")
                Next

            Next

            btnUpDeliveryDates.Visible = intDatesUpCount > 0
            btnUpExtend.Visible = intDatesUpCount > 0
            btnUpCommission.Visible = blnCommission
            btnUpVoyage.Visible = intVoyageUpCount > 0
            btnUpTnA.Visible = intTnAUpCount > 0
            btnUpReviseTnA.Visible = intReviseTnAUpCount > 0
            btnUpAddActivity.Visible = intAddActivityUpCount > 0
        End Sub
#End Region
#Region " Display SKU Data "
        Public Sub DisplaySKUHeader()
            ' -- Set Description & Set Qty ------------------------------------------------
            If dtContextInfo.Rows(0).Item("ItemID") <> Trim(dtContextInfo.Rows(0).Item("SetItemID")) Then
                Response.Write("<tr>")
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom'>&nbsp;Set Description&nbsp;</td>")
                Response.Write("<td width='78%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                If Trim(dtContextInfo.Rows(0).Item("SetItemID")) <> "" Then Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("SetItemID") & Chr(34) & ")' class='AncHomePage'>")
                If Trim(dtContextInfo.Rows(0).Item("SetItemID")) = "" Then
                    Response.Write(dtContextInfo.Rows(0).Item("ItemSet"))
                Else
                    Response.Write(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("SetItemNo"), 2))
                End If
                If Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) <> "" Then Response.Write(" (" & Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) & ")")
                Response.Write("</a>&nbsp;</td>")

                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='AncHomePage'>Quantity</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td width='28%' nowrap align='right' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("" & Format(dtContextInfo.Rows(0).Item("SetQty"), "##,##0") & "")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------------------------

            ' -- Item Ref - Customer, Vendor, & Delivery Date -----------------------------
            Response.Write("<TR>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom'>&nbsp;")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='AncHomePage'>Customer Ref.</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='AncHomePage'>" & dtContextInfo.Rows(0).Item("CustomerItemRef") & "</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='AncHomePage'>Vendor Ref.</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='AncHomePage'>" & dtContextInfo.Rows(0).Item("VendorItemRef") & "</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;Delivery Date&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("DeliveryDt")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</TR>")
            ' -----------------------------------------------------------------------------

            ' -- Item Description & Confirmed Delivery ---------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom'>&nbsp;Item Description&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")' class='AncHomePage'>" & dtContextInfo.Rows(0).Item("ItemDescr") & "</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;Code&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")' class='AncHomePage'>")
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                Response.Write(Trim(dtContextInfo.Rows(0).Item("ItemNo")))
            Else
                Response.Write(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("ItemNo"), 2))
            End If
            If Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) <> "" Then Response.Write(" (" & Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) & ")")
            Response.Write("</a>&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;Conf. Delivery &nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ConfirmDelDt")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- UPC, Qty & Ex Factory ---------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom'>&nbsp;")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='AncHomePage'>BarCode</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='AncHomePage'>" & dtContextInfo.Rows(0).Item("UPCNo") & "</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & ")' class='AncHomePage'>Item Qty</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("" & Format(dtContextInfo.Rows(0).Item("SetQty") * dtContextInfo.Rows(0).Item("QtySet"), "##,##0") & "")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;Ex-Factory&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ExFactory")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------			        

            ' -- Production Route & Calendar Days -----------------------------------------
            If Trim(dtContextInfo.Rows(0).Item("TnAID")) <> "" Then
                Response.Write("<tr>")
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom'>&nbsp;Production Route&nbsp;</td>")
                Response.Write("<td width='78%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("TnAID") & Chr(34) & ")' class='AncHomePage'>" & dtContextInfo.Rows(0).Item("TnADescr") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;Calendar Days&nbsp;</td>")
                Response.Write("<td width='28%' nowrap align='right' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("" & Format(dtContextInfo.Rows(0).Item("TnADays"), "##,##0") & "")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
            End If

            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom'>&nbsp;Start Date&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("StartDt")) & "")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;End Date&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("EndDt")) & "")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            If dtContextInfo.Rows(0).Item("NoOfExtension") > 0 Then
                Response.Write("&nbsp;" & FrontObject.GetNthString(dtContextInfo.Rows(0).Item("NoOfExtension")))
            End If
            Response.Write("&nbsp;Delivery Extn.&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            If IsDBNull(dtContextInfo.Rows(0).Item("ExtendedDt")) Then
                Response.Write("&nbsp;- None -&nbsp;")
            Else
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ExtendedDt")) & "")
            End If
            Response.Write("&nbsp;<IMG style='CURSOR: pointer' onclick='javascript:CallForm(" & Chr(34) & "EXDLY" & Chr(34) & "," & Chr(34) & Chr(34) & ")' alt='Delivery Extension(s)' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/redo.gif' name='imgDlyExtn' TabIndex='83'>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------


        End Sub
        Public Sub DisplayPODetailsForSKU()

        End Sub
#End Region

#End Region

#Region " Save Data "
        Private Sub btnUpDeliveryDates_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpDeliveryDates.ServerClick
            Dim strQry, arrTemp(), arrval() As String
            Dim i, intError As Integer
            Dim blnDirty As Boolean
            Dim dtModLog As DataTable
            Dim drPODtl() As DataRow

            'Updating the DataTable
            strQry = Trim(Request("hdSave"))
            If Trim(strQry) = "" Then Exit Sub
            arrTemp = Split(strQry, "|~!")
            If IsNothing(arrTemp) Then Exit Sub

            intError = 0
            For i = 0 To arrTemp.Length - 1
                arrval = Split(arrTemp(i), "|")
                If arrval.Length < 9 Then ReDim Preserve arrval(8)
                If Val(arrval(1)) <> 1 Then Continue For

                drPODtl = dtPODtl.Select("POItemHdrRowID = '" & Trim(arrval(0)) & "'")
                If drPODtl.Length < 1 Then Continue For

                blnDirty = False

                ' ---- Create Mod Log ------------------------------------------------
                dtModLog = POFxn.CreateModLog
                ' --------------------------------------------------------------------

                ' ---- Verify Values that are dirty ----------------------------------
                If POFxn.SetValueToDataRowX(drPODtl(0), "DeliveryDt", Trim(arrval(2)), dtModLog, "036", Trim(arrval(0)), "POItemHdr", "Delivery date changed from #old# to #new#", "D") Then blnDirty = True
                If POFxn.SetValueToDataRowX(drPODtl(0), "ConfirmDelDt", Trim(arrval(3)), dtModLog, "037", Trim(arrval(0)), "POItemHdr", "Conf. Delivery date changed from #old# to #new#", "D") Then blnDirty = True
                If POFxn.SetValueToDataRowX(drPODtl(0), "ExFactory", Trim(arrval(4)), dtModLog, "038", Trim(arrval(0)), "POItemHdr", "Ex-factory date changed from #old# to #new#", "D") Then blnDirty = True
                If POFxn.SetValueToDataRowX(drPODtl(0), "ETD", Trim(arrval(5)), dtModLog, "039", Trim(arrval(0)), "POItemHdr", "PO ETD changed from #old# to #new#", "D") Then blnDirty = True
                If POFxn.SetValueToDataRowX(drPODtl(0), "InDCDate", Trim(arrval(6)), dtModLog, "040", Trim(arrval(0)), "POItemHdr", "InDCDate changed from #old# to #new#", "D") Then blnDirty = True
                If POFxn.SetValueToDataRowX(drPODtl(0), "InStoreDate", Trim(arrval(7)), dtModLog, "042", Trim(arrval(0)), "POItemHdr", "InStoreDate changed from #old# to #new#", "D") Then blnDirty = True
                If Not blnDirty Then Continue For
                ' --------------------------------------------------------------------

                ' ---- Update PO Item Header -----------------------------------------
                strQry = " Update PoItemHdr set "

                If blnShowCommercialInfo Then
                    strQry &= " DeliveryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrval(2))) & ", " & _
                        " ConfirmDelDt = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrval(3))) & ", " & _
                        " InDCDate = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrval(6))) & ", " & _
                        " InStoreDate = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrval(7))) & ", "
                End If

                strQry &= " ShipTargetDt = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrval(8))) & ", " & _
                    " ExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrval(4))) & ", " & _
                    " ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrval(5))) & ", " & _
                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & Trim(arrval(0)) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then intError += 1
                ' --------------------------------------------------------------------
            Next

            If intError > 0 Then
                ErrorCode2Msg("Could not update the delivery dates for some of the Items")
            End If
            LoadData()
            intRefreshParent = 1
        End Sub
        Private Sub btnUpCommission_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpCommission.ServerClick
            Dim strQry, arrTemp(), arrval() As String
            Dim i, intError, intThisError As Integer
            Dim drPODtl() As DataRow

            'Updating the DataTable
            strQry = Trim(Request("hdSave"))
            If Trim(strQry) = "" Then Exit Sub
            arrTemp = Split(strQry, "|~!")
            If IsNothing(arrTemp) Then Exit Sub

            intError = 0
            For i = 0 To arrTemp.Length - 1
                arrval = Split(arrTemp(i), "|")
                If arrval.Length < 6 Then ReDim Preserve arrval(5)
                If Val(arrval(1)) = 1 Then
                    drPODtl = dtPODtl.Select("POItemHdrRowID = '" & Trim(arrval(0)) & "'")
                    If drPODtl.Length > 0 Then
                        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                            ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                            Exit Sub
                        End If
                        intThisError = 0

                        ' ---- Update PO Item Header -----------------------------------------
                        strQry = " Update PoItemHdr set " & _
                            " CommissionCustomerPage = " & Val(arrval(2)) & ", " & _
                            " CommissionVendorPage = " & Val(arrval(3)) & ", " & _
                            " CustomerComAmtType = " & Val(arrval(4)) & ", " & _
                            " VendorComAmtType = " & Val(arrval(5)) & ", " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & Trim(arrval(0)) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            intThisError = 1
                        End If
                        ' --------------------------------------------------------------------
                        If intThisError = 0 Then CommonFxn.ExecuteQuery("Commit Tran")
                        intError += intThisError
                    End If
                End If
            Next


            If intError > 0 Then
                ErrorCode2Msg("Could not update the Commission %age for some of the Items")
            End If
            LoadData()
            intRefreshParent = 1
        End Sub
        Private Sub btnUpExtend_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpExtend.ServerClick
            Dim strQry, arrTemp(), arrval(), strExtnRemarks, strDlyExtRowID As String
            Dim i, intThisError, intError As Integer

            strQry = Trim(Request("hdSave"))
            strExtnRemarks = Trim(Request("hdExtnRemarks"))
            If Trim(strQry) = "" Then Exit Sub
            arrTemp = Split(strQry, "|~!")
            If IsNothing(arrTemp) Then Exit Sub

            intError = 0
            For i = 0 To arrTemp.Length - 1
                arrval = Split(arrTemp(i), "|")
                If arrval.Length < 6 Then ReDim Preserve arrval(5)
                If Val(arrval(1)) <> 1 Then Continue For

                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                    Exit Sub
                End If

                intThisError = 0

                ' -- Save Extended Delivery Date -------------------------------------
                strDlyExtRowID = CommonFxn.GenerateNewID("POItemHdrDeliveryExtension")
                strQry = " Insert into POItemHdrDeliveryExtension (pRowID, LocID, POItemHdrID, " & _
                    " ExtendedDt, ExFactory, ExtnRemarks, recDirty, recEnable, recUser) " & _
                    " values( '" & strDlyExtRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(arrval(0)) & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrval(2))) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrval(4))) & ", " & _
                    " '" & Replace(strExtnRemarks, "'", "''") & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    intThisError = 1
                End If
                ' --------------------------------------------------------------------

                ' ---- Update PO Item Header -----------------------------------------
                If intThisError = 0 Then
                    strQry = " Update PoItemHdr set " & _
                        " ExtendedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrval(2))) & ", " & _
                        " ExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrval(4))) & ", " & _
                        " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & Trim(arrval(0)) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        intThisError = 1
                    End If
                End If
                ' --------------------------------------------------------------------

                ' ---- Update Mod Log ------------------------------------------------
                If intThisError = 0 Then POFxn.InsertModLog("041", Trim(arrval(0)), "POItemHdr", "Delivery date is extended to " & CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(Trim(arrval(2)))) & "")
                ' --------------------------------------------------------------------

                ' Update Test Report ActualDt in TnA, Added by Mohit on 20 Jun 2015 for Indian Inc
                If CommonFxn.GetValidationValue(22) > 0 AndAlso intThisError = 0 Then
                    POFxn.ValidateTestReport(Trim(arrval(0)))
                End If

                If intThisError = 0 Then CommonFxn.ExecuteQuery("Commit Tran")
                intError += intThisError
            Next


            If intError > 0 Then
                ErrorCode2Msg("Could not update the delivery dates for some of the Items")
            End If
            LoadData()
            intRefreshParent = 1
        End Sub
        Protected Sub btnUpVoyage_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpVoyage.ServerClick
            Dim strQry, strIDs, arrVals() As String

            strIDs = Trim(Request("chkVoyage"))
            arrVals = Split(Trim(Request("hdVoyageDetails")), "!~|")

            If Trim(strIDs) = "" Then Exit Sub
            If IsNothing(arrVals) Then Exit Sub
            If arrVals.Length < 6 Then Exit Sub

            strQry = " Update PoItemHdr set " & _
                " ShipModeID = " & IIf(Trim(arrVals(0)) = "", "null", "'" & Trim(arrVals(0)) & "'") & ", " & _
                " PortofLoadingID = " & IIf(Trim(arrVals(2)) = "", "null", "'" & Trim(arrVals(2)) & "'") & ", " & _
                " PortofDischargeID = " & IIf(Trim(arrVals(4)) = "", "null", "'" & Trim(arrVals(4)) & "'") & ", " & _
                " Destination = '" & Replace(Trim(arrVals(5)), "'", "''") & "', " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID in ('" & Trim(Replace(strIDs, ",", "','")) & "') "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not update the Voyage for some of the Items")
            End If
            LoadData()
            intRefreshParent = 1
        End Sub
        Protected Sub btnUpTnA_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpTnA.ServerClick
            Dim strIDs, arrTemp(), strView As String
            Dim i, intDaysDifference, intError As Integer
            Dim dtStartDt, dtEndDt As Object

            ' ---- Get Form Data -------------------------------------------------
            strStartDate = Trim(Request("hdTnAStartDt"))
            strEndDate = Trim(Request("hdTnAEndDt"))
            intDaysDifference = CommonFxn.DateCheck.GetStringDatesDifference(strStartDate, strEndDate)

            strIDs = Trim(Request("chkTnA"))
            If Trim(strIDs) = "" Then Exit Sub
            arrTemp = Split(strIDs, ",")
            If IsNothing(arrTemp) Then Exit Sub
            ' --------------------------------------------------------------------

            ' -- Server side Validation -----------------------------------------------------
            ' Start Date
            strView = FrontObject.IsHoliday(strStartDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strStartDate = FrontObject.GetWorkingDay(strStartDate, , 1)
                ErrorCode2Msg("Cannot Start T & A on " & strView & ", use " & strStartDate & " instead")
                Exit Sub
            End If

            ' Delivery Target
            strView = FrontObject.IsHoliday(strEndDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strEndDate = FrontObject.GetWorkingDay(strEndDate, , -1)
                ErrorCode2Msg("Cannot target delivery on " & strView & ", use " & strEndDate & " instead")
                Exit Sub
            End If

            ' Day Difference
            If intDaysDifference < 0 Then
                ErrorCode2Msg("Incorrect date range.")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ---- Validate Dates ------------------------------------------------
            intError = 0 : dtStartDt = DBNull.Value : dtEndDt = DBNull.Value
            Try
                dtStartDt = CommonFxn.DateCheck.GetStringToDate(strStartDate)
                dtEndDt = CommonFxn.DateCheck.GetStringToDate(strEndDate)
            Catch ex As Exception
                intError = 1
            End Try

            If intError < 1 Then If IsDBNull(dtStartDt) Or IsDBNull(dtEndDt) Then intError = 1
            If intError < 1 Then If CommonFxn.DateCheck.GetDatesDifference(dtStartDt, dtEndDt) < 1 Then intError = 1
            If intError > 0 Then
                ErrorCode2Msg("The TnA Start / End Date is invalid.  Could not generate TnA.")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' ---- Generate TnA --------------------------------------------------
            intError = 0
            For i = 0 To arrTemp.Length - 1
                If Not POFxn.GeneratePOTnA(arrTemp(i), dtStartDt, dtEndDt) Then
                    intError += 1
                End If
            Next

            If intError > 0 Then
                ErrorCode2Msg("Could not generate TnA for some of the Items")
            End If
            ' --------------------------------------------------------------------

            LoadData()
            intRefreshParent = 1
        End Sub
        Protected Sub btnUpReviseTnA_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpReviseTnA.ServerClick
            Dim strIDs, arrTemp(), strView As String
            Dim i, intError As Integer
            Dim dtRevisedTnAEndDt As Object

            ' ---- Get Form Data ------------------------------------------------------------
            strReviseTnAEndDate = Trim(Request("hdRevisedTnAEndDt"))

            strIDs = Trim(Request("chkReviseTnA"))
            If Trim(strIDs) = "" Then Exit Sub
            arrTemp = Split(strIDs, ",")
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
                If Not POFxn.RevisePOTnA(arrTemp(i), dtRevisedTnAEndDt) Then
                    intError += 1
                End If
            Next

            If intError > 0 Then
                ErrorCode2Msg("Could not revise TnA for some of the Items")
            End If
            ' -------------------------------------------------------------------------------

            LoadData()
            intRefreshParent = 1
        End Sub
        Private Sub btnUpAddActivity_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpAddActivity.ServerClick
            Dim i, intError As Integer
            Dim strQry, strView, strIDs, arrTemp(), arrVals(), strNewRowID, strSubTeamID, strSubActivityID, strSubActEstimatedDt As String

            ' ---- Get Form Data -------------------------------------------------
            strIDs = Trim(Request("chkAddActivity"))
            If Trim(strIDs) = "" Then Exit Sub
            arrTemp = Split(strIDs, ",")
            If IsNothing(arrTemp) Then Exit Sub

            arrVals = Split(Trim(Request("hdActivityDetails")), "!~|")
            If IsNothing(arrVals) Then Exit Sub
            If arrVals.Length < 4 Then Exit Sub


            strNewActivityDs = Trim(arrVals(0))
            strNewActivityID = Trim(arrVals(1))
            strSubTeamID = Mid(Trim(arrVals(2)), 3, 10)
            strReviseTnAEndDate = Trim(arrVals(3))
            strStartDate = Trim(arrVals(4))
            intNewActivityType = Val(arrVals(5))

            If Trim(strNewActivityID) = "" Then Exit Sub
            If Trim(strReviseTnAEndDate) = "" Then Exit Sub
            ' -------------------------------------------------------------------------------

            ' -- Server side Validation -----------------------------------------------------
            strView = FrontObject.IsHoliday(strReviseTnAEndDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strReviseTnAEndDate = FrontObject.GetWorkingDay(strReviseTnAEndDate, , -1)
                ErrorCode2Msg("Cannot target activity on " & strView & ", use " & strReviseTnAEndDate & " instead")
                Exit Sub
            End If

            If InStr("__2__3__", "_" & Format(intNewActivityType, "0") & "_") > 0 Then
                If Trim(strStartDate) = "" Then Exit Sub
                strView = FrontObject.IsHoliday(strStartDate, 0)
                If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                    strStartDate = FrontObject.GetWorkingDay(strStartDate, , -1)
                    ErrorCode2Msg("Cannot target activity on " & strView & ", use " & strStartDate & " instead")
                    Exit Sub
                End If
            Else
                strStartDate = strReviseTnAEndDate
            End If
            ' -------------------------------------------------------------------------------

            ' -- Get Sub Activity ID --------------------------------------------------------
            strSubActivityID = "" : strSubActEstimatedDt = ""
            If InStr("__5__6__7__8__", "_" & Format(intNewActivityType, "0") & "_") > 0 Then
                strSubActivityID = POFxn.GetFirstSubActivity(strNewActivityID, Val(strPOTypeID))
                If Trim(strSubActivityID) <> "" Then strSubActEstimatedDt = IIf(Trim(strStartDate) <> "", strStartDate, strReviseTnAEndDate)
            End If
            ' -------------------------------------------------------------------------------


            ' -- Add Activity ---------------------------------------------------------------
            intError = 0
            For i = 0 To arrTemp.Length - 1

                ' -- Check Activity -------------------------------------------------------------
                strView = FrontObject.RetrieveInfo("POTnA", "POItemDtlRowID = '" & Trim(arrTemp(i)) & "' And ActivityID = '" & Trim(strNewActivityID) & "' ", "Count(*)")
                ' -------------------------------------------------------------------------------

                ' -- Add Activity ---------------------------------------------------------------
                If Val(strView) < 1 Then
                    strNewRowID = CommonFxn.GenerateNewID("PoTnA")
                    strQry = " INSERT INTO PoTnA (pRowID, LocID, POItemDtlRowID, " & _
                        " ActivityID, NotRqd, EstimatedDt, StartEstimatedDt, SubTeamID, " & _
                        " ActualDt, sysEstimated, StartsysEstimated, SubActDueID, SubActEstimatedDt, recEnable, recDirty, recUser) " & _
                        " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(arrTemp(i)) & "', '" & Trim(strNewActivityID) & "', 0, " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(strReviseTnAEndDate) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(strStartDate) & ", " & _
                        " '" & strSubTeamID & "', Null, Null, Null, " & _
                        " " & IIf(Trim(strSubActivityID) = "", "Null", "'" & Trim(strSubActivityID) & "'") & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(strSubActEstimatedDt) & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "') "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        intError += 1
                    End If

                    ' -- Update POItemDtl --------------------------------------------------------
                    If Not POFxn.UpdatePOItemProductionQty(Trim(arrTemp(i))) Then intError += 1
                    ' ----------------------------------------------------------------------------
                End If

                ' -------------------------------------------------------------------------------
            Next

            If intError > 0 Then
                ErrorCode2Msg("Could not add activity into some of the TnAs")
            End If
            ' -------------------------------------------------------------------------------

            LoadData()
            intRefreshParent = 1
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
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POWizard,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('POWIZARD', POWizard, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("   if(" & intRefreshParent & " == 1 && window.opener.document.Form1 != null) window.opener.document.Form1.submit();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Set Checkbox ----------------------------------------------------
            sbScript.Append("OnChkDatesAll(0);" & vbNewLine)
            sbScript.Append("OnChkDatesAll(8);" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
