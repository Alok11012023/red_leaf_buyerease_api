Namespace BuyerEaseBH

    Partial Class POTnAWizard
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtContextInfo, dtTnADtl As New DataTable

        Public strOptionID, strRemoveStatus, strPOItemDtlRowID, strPOTnARowID, strPOTypeID, strPOTypeDescr, strActaulDt, strUserPref, _
                strUserTeam, strCaptionConfigPrefix, strItemSearch, strActivityDone As String
        Public intDtFormat, intMode, intCloseMe, intRefreshParent, intActivityType, intActivityStatus As Integer
        Public blnTarget, blnActual, blnActualSys, blnExtendedDisplay As Boolean
        Public blnShowCommercialInfo, blnShowCompany, blnShowCustomer, blnShowVendor, blnMaintainTargetRevisionLog, IsPOApprovalEnabled, blnSeachSelected As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(POTnAWizard))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Request("OptionID")
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnExtendedDisplay = True

            strPOItemDtlRowID = Trim(Request("POItemDtlRowID"))
            strPOTnARowID = Trim(Request("POTnARowID"))
            If Trim(Request("hdPOTnARowID")) <> "" Then strPOTnARowID = Trim(Request("hdPOTnARowID"))
            If Trim(Request("txtSearch")) <> "" Then strItemSearch = Trim(Request("txtSearch"))
            If Trim(Request("hdActivityDone")) <> "" Then strActivityDone = Trim(Request("hdActivityDone"))
            If Val(Request("hdActivityStatus")) > 0 Then intActivityStatus = Trim(Request("hdActivityStatus"))
            blnSeachSelected = (Val(Request("chkSearch")) > 0)

            If Not LoadActivityDetails() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            strActaulDt = Trim(Request("ActualDt"))


            strUserPref = Trim(Request("UserPref"))
            If Trim(strUserPref) = "" Then strUserPref = CommonFxn.User.UserPreferences.Item("POTnAWizard")
            If Trim(strUserPref) = "" Then strUserPref = "00000" & "00000" & "11110" & "01000"

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)

            ErrorCode2Msg()
            Me.Title = strPOTypeDescr & " - Time n Activity Wizard"
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function
        Private Function LoadActivityDetails() As Boolean
            If Page.IsPostBack Then Return True
            If String.IsNullOrEmpty(strPOItemDtlRowID) And String.IsNullOrEmpty(strPOTnARowID) Then Return False

            Dim strQry As String
            If Not String.IsNullOrEmpty(strPOItemDtlRowID) Then
                strQry = " AND POTnA.POItemDtlRowID = '" & strPOItemDtlRowID & "' "
            Else
                strQry = " AND POTnA.POItemDtlRowID IN (SELECT POTnA1.POItemDtlRowID FROM POTnA POTnA1 " _
                    & " Where POTnA1.POItemDtlRowID = POTnA.POItemDtlRowID AND POTnA1.pRowID = '" & strPOTnARowID & "' ) "
            End If

            strQry = " SELECT POTnA.pRowID As POTnAID, " & _
                 "  ActivityDescr = gmAct.MainDescr " & _
                 "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Or ISNULL(POTnA.AddOnInfo,'') <> '' Then ' [' Else '' End) " & _
                 "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Then ISNULL(mm.ItemDescr,'') Else '' End)  " & _
                 "      + (Case When ISNULL(mm.ItemDescr,'') <> '' AND ISNULL(POTnA.AddOnInfo,'') <> '' Then ' - ' Else '' End) " & _
                 "      + (Case When ISNULL(POTnA.AddOnInfo,'') <> '' Then ISNULL(POTnA.AddOnInfo,'') Else '' End)  " & _
                 "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Or ISNULL(POTnA.AddOnInfo,'') <> '' Then ']' Else '' End) " & _
                 " FROM POTnA  " & _
                 " INNER JOIN GenMst gmAct on gmAct.GenID = '045' And gmAct.pGenRowID = POTnA.ActivityID " & _
                 " Left Join vwMaterialMst mm On mm.pRowID = POTnA.MaterialID " & _
                 " WHERE 1=1 " & strQry & " " & _
                 " Order by ActivityDescr "
            Dataset = CommonFxn.GetData(strQry)
            If IsNothing(Dataset) OrElse Dataset.Tables.Count < 1 OrElse Dataset.Tables(0).Rows.Count < 1 Then Return False

            strQry = FrontObject.JSComboArrayX(Dataset.Tables(0), "Activity", False)
            ViewState("ActivityList") = strQry

            If String.IsNullOrEmpty(strPOTnARowID) Then strPOTnARowID = Dataset.Tables(0).Rows(0).Item("POTnAID")
            Return True
        End Function

        Private Function LoadData() As Boolean
            Dim strSql As String

            If CommonFxn.User.ContactType > 0 Then Return False
            ' ------- Load Header Data --------------------------------------
            strSql = " Select POTnA.pRowID As POTnAID, ISNULL(POTnA.ActivityID,'') As ActivityID, ISNULL(POTnA.MaterialID,'') As MaterialID, " & _
                " ISNULL(gd.MainDescr,'') As ActivityName, ISNULL(gd.numVal3,0) As ActivityType, ISNULL(gd.numVal6,0) As ActivityStage, " & _
                " POTnA.StartEstimatedDt, POTnA.EstimatedDt, POTnA.ActualDt, POTnA.StartActualDt, " & _
                " " & _
                " POHdr.POType, POHdr.pRowID As POID, POHdr.Status, POHdr.OrderType, POHdr.ColorID, " & _
                " ISNULL(POHdr.SeasonID, '') As SeasonID, SeasonDescr = (CASE WHEN ISNULL(gmSeason.Abbrv,'') <> '' THEN ISNULL(gmSeason.Abbrv,'') ELSE ISNULL(gmSeason.MainDescr,'') END), " & _
                " ISNULL(SetItm.ThemeID,'') As ThemeID, ISNULL(genTheme.MainDescr,'') As ThemeDescr, " & _
                " ISNULL(GenPOLvl.MainDescr,'') as POLevelDescr, " & _
                " POHdr.IIPONo As IIPONo, POHdr.ReciptDate, " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerName, " & _
                " ISNULL(AssoDept.DeptID,'') As DeptID, ISNULL(gdDept.MainDescr,'') as DeptName, " & _
                " POHdr.VendorID, vend.DisplayName As VendorName, " & _
                " ISNULL(POHdr.MerchID,'') As MerchID, ISNULL(Mer.DisplayName,'') as VendorContactName, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') as CompanyName, " & _
                " ISNULL(POHdr.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, ISNULL(teamCo.UserName,'') as Coordinator, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeamID, ISNULL(stMR.UserName,'') As MRTeam,  " & _
                " ISNULL(POHdr.LRID,'') As LRTeamID,  ISNULL(stLR.UserName,'') As LRTeam, " & _
                " ISNULL(POHdr.QRID,'') As QRTeamID, ISNULL(stQR.UserName,'') As QRTeam, " & _
                " ISNULL(POHdr.QPAID,'') QPATeamID,  ISNULL(stQPA.UserName,'') As QPATeam, " & _
                " " & _
                " POItemHdr.pRowID As POItemHdrID, POItemHdr.Status As POItemStatus, POItemHdr.ItemSet, " & _
                " " & _
                " ISNULL(setItm.ItemNo,'') As SetItemNo, ISNULL(gdHdrColor.MainDescr,'') As SetColorDescr, " & _
                " ISNULL(setItm.IntroCode,'') As IntroCode, ISNULL(setItm.ItemBriefDescr,'') As ItemBriefDescr, " & _
                " POItemHdr.CustomerItemRef, POItemHdr.CustomerItemRef2, POItemHdr.CustomerItemDescr, POItemHdr.VendorItemRef, POItemHdr.UPCNo, " & _
                " ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)) As DelvTgtDt," & _
                " " & _
                " POItemDtl.pRowID As POItemDtlID, POItemDtl.ItemID, itm.ItemNo, " & _
                " POItemDtl.StartDt As TnAStartDt, POItemDtl.EndDt As TnAEndDt, " & _
                " ISNULL(POItemDtl.ColorID,'') As ItemColorID, ISNULL(gdDtlColor.MainDescr,'') As ItemColorDescr, " & _
                " ISNULL(itm.ProdID,'') As ProductID, ISNULL(gdProd.MainDescr,'') As ProductDescr, ISNULL(gdProd.numVal2, 0) As IsColor, " & _
                " ISNULL(itm.TnAID,'') As ProdRouteID, ISNULL(TnAMst.ProdRoute,'') As ProdRouteDescr, " & _
                " CheckListCount = ISNULL((Select Count(pRowID) From GenSizeGroupMst gdChk Where gdChk.GenRowID = POTnA.ActivityID),0), " & _
                " getdate() as SysDt " & _
                " From POTnA " & _
                " Inner Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = POTnA.ActivityID " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
                " Left Join GenMst gmSeason On gmSeason.pGenRowID = POHdr.SeasonID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join UserMaster teamCO On teamCO.pUserID = Team.CoUserID " & _
                " Left Join SubTeamHeader stMR on stMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader stLR on stLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader stQR on stQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader stQPA on stQPA.pRowID = POHdr.QPAID " & _
                " Left Join GenMst GenPOLvl On GenPOLvl.pGenRowID = POHdr.POLevelID " & _
                " " & _
                " Left Join ItemMst SetItm on SetItm.pRowID = POItemHdr.ItemID " & _
                " Left Join GenMst gdHdrColor On gdHdrColor.pGenRowID = POItemHdr.ColorID And gdHdrColor.GenID = '010' " & _
                " Left join GenMst genTheme On genTheme.pGenRowID = SetItm.ThemeID And genTheme.GenID = '007' " & _
                " " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner join GenMst gdProd On gdProd.pGenRowID = itm.ProdID  " & _
                " Left join GenMst gdDtlColor On gdDtlColor.pGenRowID = POItemDtl.ColorID And gdDtlColor.GenID = '010' " & _
                " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = itm.TnAID " & _
                " " & _
                " Where POTnA.pRowID = '" & Trim(strPOTnARowID) & "' " & _
                "       And (Convert(int, POHdr.Status) <= 20 Or Convert(int, POHdr.Status) >= 70) And POItemHdr.Status <= 20 "
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            Dataset = CommonFxn.GetData(strSql)
            dtContextInfo = Dataset.Tables(0)
            If dtContextInfo.Rows.Count < 1 Then Return False
            intActivityType = Val(dtContextInfo.Rows(0).Item("ActivityType"))
            ' ---------------------------------------------------------------

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtContextInfo.Rows(0).Item("POType")
            strPOTypeDescr = CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31-01", "76~21-01"))
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"
            blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypeID) < 50, "301015", "302015") & "011") _
                Or Not CommonFxn.GetOption(IIf(Val(strPOTypeID) < 50, "301015", "302015") & "044")
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0
            blnMaintainTargetRevisionLog = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~54")) < 1
            '------------------------------------------------------------------
            ' =========================================================================================

            ' -- User Rights ------------------------------------------------------------
            blnTarget = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnActualSys = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014")
            blnActual = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "012") _
                    And (Mid(dtContextInfo.Rows(0).Item("ActivityID"), 1, 3) <> "SYS" Or blnActualSys)
            intMode = 2

            '' --- Load TnA Details -----------------------------------------------------
            'If Not Page.IsPostBack Then
            '    LoadTnADetails()
            'End If
            '' --------------------------------------------------------------------------
            Return True
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function LoadActivityType(ByVal strPOTnAID As String) As Int16
            Dim iVal As Int16
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Trim(strPOTnAID) = "" Then Return -1
            iVal = Val(FrontObject.RetrieveInfo("POTnA, GenMst gmAct", "gmAct.pGenRowID = POTnA.ActivityID AND gmAct.GenID = '045' AND POTnA.pRowID='" & Trim(strPOTnAID) & "' ", "ISNULL(gmAct.numVal3,0)", True))
            Return iVal
        End Function
#End Region

#Region " Display Context "
        Public Sub DisplayContextHeader()

            ' 1 - Customer
            ' 2 - Vendor
            ' 3 - MR
            ' 4 - Buyer
            ' 5 - Vendor Contact
            ' 6 - LR
            ' 7 - Department
            ' 8 - Team
            ' 9 - QR
            ' 10 - QPA
            ' 11 - Month of Latest Delivery Target Date
            ' 12 - Month of Activity Target Date
            ' 13 - Production Route
            ' 14 - Product
            ' 15 - Season
            ' 16 - PO No.
            ' 17 - Customer Ref
            ' 18 - Color
            ' 19 - Theme
            ' 20 - Item ID

            Dim strPORef, strItemBody, strPOTooltip, strItemRef, strItemTooltip, strValue As String
            ' -- Build PO Tooltip ---------------------------------------------------------
            strPORef = "" : strItemBody = ""
            If Trim(dtContextInfo.Rows(0).Item("BuyerPONo")) <> "" Then
                strPORef = Trim(dtContextInfo.Rows(0).Item("BuyerPONo"))
            Else
                strPORef = Trim(dtContextInfo.Rows(0).Item("POID"))
            End If
            If Trim(dtContextInfo.Rows(0).Item("BuyerPONo")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " No.:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("BuyerPONo")), "'", "&#039;") & "<br />"
            If Not IsDBNull(dtContextInfo.Rows(0).Item("BuyerPODt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " Date:</b> " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("BuyerPODt")) & "<br />"
            strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21"))) & ":</b> " & Trim(dtContextInfo.Rows(0).Item("IIPONo")) & "<br />"
            If Not IsDBNull(dtContextInfo.Rows(0).Item("ReciptDate")) Then strItemBody &= "<b>" & IIf(blnShowCustomer, "Received", "Issued") & " On:</b> " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ReciptDate")) & "<br />"
            strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(dtContextInfo.Rows(0).Item("POID"), 3) & "<br />"
            If dtContextInfo.Rows(0).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtContextInfo.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
            If dtContextInfo.Rows(0).Item("ColorID") < 2 Then strItemBody &= " PO Color is <b>" & IIf(dtContextInfo.Rows(0).Item("ColorID") = 0, "Red", "Yellow") & "</b><br />"
            If Trim(dtContextInfo.Rows(0).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Trim(dtContextInfo.Rows(0).Item("POLevelDescr")) & "<br />"
            If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
            If blnShowCustomer Then
                If Trim(dtContextInfo.Rows(0).Item("CustomerName")) <> "" Then strItemBody &= "<b>Customer:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("CustomerName")), "'", "&#039;") & "<br />"
                If Trim(dtContextInfo.Rows(0).Item("BuyerName")) <> "" Then strItemBody &= "<b>Buyer:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("BuyerName")), "'", "&#039;") & "<br />"
                If Trim(dtContextInfo.Rows(0).Item("DeptName")) <> "" Then strItemBody &= "<b>Department:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("DeptName")), "'", "&#039;") & "<br />"
            Else
                If Trim(dtContextInfo.Rows(0).Item("CompanyName")) <> "" Then strItemBody &= "<b>Company:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("CompanyName")), "'", "&#039;") & "<br />"
            End If
            If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
            If blnShowVendor Then
                If Trim(dtContextInfo.Rows(0).Item("VendorName")) <> "" Then strItemBody &= "<b>Vendor:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("VendorName")), "'", "&#039;") & "<br />"
                If Trim(dtContextInfo.Rows(0).Item("VendorContactName")) <> "" Then strItemBody &= "<b>Vendor Contact:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("VendorContactName")), "'", "&#039;") & "<br />"
            Else
                If Trim(dtContextInfo.Rows(0).Item("CompanyName")) <> "" Then strItemBody &= "<b>Company:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("CompanyName")), "'", "&#039;") & "<br />"
            End If
            If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
            If Trim(dtContextInfo.Rows(0).Item("TeamDescr")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & ":</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("TeamDescr")), "'", "&#039;") & "<br />"
            If Trim(dtContextInfo.Rows(0).Item("Coordinator")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & ":</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("Coordinator")), "'", "&#039;") & "<br />"
            If Trim(dtContextInfo.Rows(0).Item("MRTeam")) <> "" Then strItemBody &= "<b>MR:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("MRTeam")), "'", "&#039;") & "<br />"
            If Trim(dtContextInfo.Rows(0).Item("QRTeam")) <> "" Then strItemBody &= "<b>QR:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("QRTeam")), "'", "&#039;") & "<br />"
            If Trim(dtContextInfo.Rows(0).Item("LRTeam")) <> "" Then strItemBody &= "<b>LR:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("LRTeam")), "'", "&#039;") & "<br />"
            If Trim(dtContextInfo.Rows(0).Item("QPATeam")) <> "" Then strItemBody &= "<b>QPA:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("QPATeam")), "'", "&#039;") & "<br />"

            strPOTooltip = ""
            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                strPOTooltip = "title='header=[" & Replace(Trim(strPORef), "'", "&#039;") & "&nbsp;" _
                    & "<sup class=ErrorMessage>" & IIf(dtContextInfo.Rows(0).Item("Status") = "65", "Closed", IIf(dtContextInfo.Rows(0).Item("Status") = "50", "Cancel", IIf(dtContextInfo.Rows(0).Item("Status") = "70", "Approved", IIf(dtContextInfo.Rows(0).Item("Status") = "20", "On Hold", IIf(IsPOApprovalEnabled, "Pending", ""))))) & "</sup>" _
                    & "] " _
                    & "body=[<span>" & strItemBody & "</span>]'"
            End If
            ' -----------------------------------------------------------------------------

            strItemRef = "" : strItemBody = ""
            If blnShowCustomer And Trim(dtContextInfo.Rows(0).Item("CustomerItemRef")) <> "" Then
                strItemRef = Trim(dtContextInfo.Rows(0).Item("CustomerItemRef"))
            ElseIf blnShowVendor And Trim(dtContextInfo.Rows(0).Item("VendorItemRef")) <> "" Then
                strItemRef = Trim(dtContextInfo.Rows(0).Item("VendorItemRef"))
            End If
            If Trim(strItemRef) <> "" Then
                If Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) & ")"
            ElseIf Trim(dtContextInfo.Rows(0).Item("SetItemNo")) <> "" Then
                strItemRef = FrontObject.removeZeros(dtContextInfo.Rows(0).Item("SetItemNo"), 2)
                If Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) & ")"
            Else
                strItemRef = Trim(dtContextInfo.Rows(0).Item("ItemSet"))
            End If

            If blnShowCustomer And Trim(dtContextInfo.Rows(0).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & ":</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
            If blnShowVendor And Trim(dtContextInfo.Rows(0).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & ":</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("VendorItemRef")), "'", "&#039;") & "<br />"
            If Trim(dtContextInfo.Rows(0).Item("CustomerItemRef2")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & ":</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("CustomerItemRef2")), "'", "&#039;") & "<br />"
            If Trim(dtContextInfo.Rows(0).Item("UPCNo")) <> "" Then strItemBody &= "<b>UPC:</b> " & Replace(Trim(dtContextInfo.Rows(0).Item("UPCNo")), "'", "&#039;") & "<br />"
            If Trim(dtContextInfo.Rows(0).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Description:</b> " & Replace(Replace(Replace(dtContextInfo.Rows(0).Item("CustomerItemDescr"), "'", "&#039;"), Chr(10), ""), Chr(13), "<br />") & "<br />"

            strItemTooltip = ""
            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                strItemTooltip = "title='header=[" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                    & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtContextInfo.Rows(0).Item("POItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</sup>" _
                    & "] " _
                    & "body=[<span>" & strItemBody & "</span>]'"
            End If
            ' -----------------------------------------------------------------------------

            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            ' -- Form Caption -------------------------------------------------------------
            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td colspan='5'>&nbsp;" & strPOTypeDescr & " - Time n Activity Wizard</td>")
            Response.Write("<td align='right'>")
            Response.Write("<input id='btnClose' class='InputTopButton' onclick='javascript:Close()' type='button' value='Exit' name='btnClose' />&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- PO No. Customer Ref & Item ID --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2' " & strPOTooltip & ">")
            Response.Write("&nbsp;" & IIf(Trim(dtContextInfo.Rows(0).Item("BuyerPONo")) <> "", "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " No.", Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21")))) & "&nbsp;")
            Response.Write("<sup id='spnAny16' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'" & strPOTooltip & ">")
            Response.Write("<input type='hidden' name='hdLinked16' id='hdLinked16' value='1|2|3|4|5|6|7|8|9|10|15' />")
            Response.Write("<input type='checkbox' name='chkAny16' id='chkAny16' value='1' onclick='SetCheckBox(16, 0)' />&nbsp;")
            Response.Write("<a class='questext Bold' id='ancAny16' href='javascript:SetCheckBox(16, 2)'>")
            Response.Write("" & strPORef & "")
            Response.Write("</a>&nbsp;&nbsp;")
            Response.Write("<a  class='questions' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & ")'>")
            If Not IsDBNull(dtContextInfo.Rows(0).Item("BuyerPODt")) Then
                Response.Write("" & IIf(blnShowCustomer, "Buyer PO Date", "PO Date") & ":&nbsp;" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("BuyerPODt")) & "")
            ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("ReciptDate")) Then
                Response.Write("" & IIf(blnShowCustomer, "Receipt Date", "Issue Date") & ":&nbsp;" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ReciptDate")) & "")
            End If
            Response.Write("</a>&nbsp;</td>")

            ' Customer Item Ref
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2' " & strItemTooltip & ">")
            Response.Write("&nbsp;" & IIf(blnShowCustomer, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")), Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33"))) & "&nbsp;")
            Response.Write("<sup id='spnAny17' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'" & strItemTooltip & ">")
            Response.Write("<input type='hidden' name='hdLinked17' id='hdLinked17' value='13|14|19|20' />")
            Response.Write("<input type='checkbox' name='chkAny17' id='chkAny17' value='1' onclick='SetCheckBox(17, 0)' />&nbsp;")
            Response.Write("<a class='questext' id='ancAny17' href='javascript:SetCheckBox(17, 2)'>")
            If blnShowCustomer And Trim(dtContextInfo.Rows(0).Item("CustomerItemRef")) <> "" Then
                Response.Write("<span class='Bold'>" & Trim(dtContextInfo.Rows(0).Item("CustomerItemRef")) & "</span>")
            ElseIf blnShowVendor And Trim(dtContextInfo.Rows(0).Item("VendorItemRef")) <> "" Then
                Response.Write("<span class='Bold'>" & Trim(dtContextInfo.Rows(0).Item("VendorItemRef")) & "</span>")
            Else
                Response.Write("Not specified")
            End If
            Response.Write("</a>&nbsp;&nbsp;")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POItemHdrID") & Chr(34) & ")' class='questext2'>")
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                Response.Write("Item Code:&nbsp;" & Trim(dtContextInfo.Rows(0).Item("ItemNo")) & "")
            Else
                Response.Write("Item Code:&nbsp;" & FrontObject.removeZeros(dtContextInfo.Rows(0).Item("ItemNo"), 2) & "")
            End If
            If Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) <> "" Then Response.Write("&nbsp;" & Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) & "")
            Response.Write("</a>&nbsp;</td>")

            '' Item ID
            strValue = Trim(dtContextInfo.Rows(0).Item("IntroCode"))
            If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(dtContextInfo.Rows(0).Item("SetItemNo"), 2)
            If Trim(dtContextInfo.Rows(0).Item("ItemBriefDescr")) <> "" Then strValue &= " (" & Trim(dtContextInfo.Rows(0).Item("ItemBriefDescr")) & ")"

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;Style&nbsp;<sup id='spnAny20' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<input type='hidden' name='hdLinked20' id='hdLinked20' value='13|14|19' />")
            Response.Write("<input type='checkbox' name='chkAny20' id='chkAny20' value='1' onclick='SetCheckBox(20, 0)' />&nbsp;")
            Response.Write("<a class='questext' id='ancAny20' href='javascript:SetCheckBox(20, 2)'>")
            Response.Write("" & strValue & "</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Customer, Color, & Product -----------------------------------------------
            Response.Write("<tr>")
            ' Customer
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;" & IIf(blnShowCustomer, "Customer", "Company") & "&nbsp;<sup id='spnAny1' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<input type='checkbox' name='chkAny1' id='chkAny1' value='1' onclick='SetCheckBox(1, 0)' />&nbsp;")
            Response.Write("<a class='questext' id='ancAny1' href='javascript:SetCheckBox(1, 2)'>")
            Response.Write("" & IIf(blnShowCustomer, dtContextInfo.Rows(0).Item("CustomerName"), dtContextInfo.Rows(0).Item("CompanyName")) & "</a>")
            Response.Write("&nbsp;</td>")

            ' Color
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;" & IIf(Val(dtContextInfo.Rows(0).Item("IsColor")) > 0, "Color", "") & "&nbsp;<sup id='spnAny18' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            If Val(dtContextInfo.Rows(0).Item("IsColor")) > 0 Then
                Response.Write("<input type='checkbox' name='chkAny18' id='chkAny18' value='1' onclick='SetCheckBox(18, 0)' />&nbsp;")
                Response.Write("<a class='questext' id='ancAny18' href='javascript:SetCheckBox(18, 2)'>")
                Response.Write("" & dtContextInfo.Rows(0).Item("ItemColorDescr") & "</a>")
            End If
            Response.Write("&nbsp;</td>")

            '' Product
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;Product&nbsp;<sup id='spnAny14' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<input type='checkbox' name='chkAny14' id='chkAny14' value='1' onclick='SetCheckBox(14, 0)' />&nbsp;")
            Response.Write("<a class='questext' id='ancAny14' href='javascript:SetCheckBox(14, 2)'>")
            Response.Write("" & dtContextInfo.Rows(0).Item("ProductDescr") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Buyer, Season, & Theme ---------------------------------------------------
            Response.Write("<tr>")
            ' Buyer
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;" & IIf(blnShowCustomer, "Buyer", "") & "&nbsp;<sup id='spnAny4' class='ErrorMessage SmallCaps' " & IIf(blnShowCustomer, "", "style='visibility:hidden'") & "></sup></td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<input type='hidden' name='hdLinked4' id='hdLinked4' value='1' />")
            If blnShowCustomer Then
                Response.Write("<input type='checkbox' name='chkAny4' id='chkAny4' value='1' onclick='SetCheckBox(4, 0)' />&nbsp;")
                Response.Write("<a class='questext' id='ancAny4' href='javascript:SetCheckBox(4, 2)'>")
                Response.Write("" & dtContextInfo.Rows(0).Item("BuyerName") & "</a>")
            End If
            Response.Write("&nbsp;</td>")

            '' Season
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;Season&nbsp;<sup id='spnAny15' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<input type='checkbox' name='chkAny15' id='chkAny15' value='1' onclick='SetCheckBox(15, 0)' />&nbsp;")
            Response.Write("<a class='questext' id='ancAny15' href='javascript:SetCheckBox(15, 2)'>")
            Response.Write("" & dtContextInfo.Rows(0).Item("SeasonDescr") & "</a>")
            Response.Write("&nbsp;</td>")

            '' Theme
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "&nbsp;<sup id='spnAny19' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<input type='checkbox' name='chkAny19' id='chkAny19' value='1' onclick='SetCheckBox(19, 0)' />&nbsp;")
            Response.Write("<a class='questext' id='ancAny19' href='javascript:SetCheckBox(19, 2)'>")
            Response.Write("" & dtContextInfo.Rows(0).Item("ThemeDescr") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Department, Vendor, & Production Route -----------------------------------
            Response.Write("<tr>")
            ' Department
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;" & IIf(blnShowCustomer, "Department", "") & "&nbsp;<sup id='spnAny7' class='ErrorMessage SmallCaps' " & IIf(blnShowCustomer, "", "style='visibility:hidden'") & "></sup></td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            If blnShowCustomer Then
                Response.Write("<input type='checkbox' name='chkAny7' id='chkAny7' value='1' onclick='SetCheckBox(7, 0)' />&nbsp;")
                Response.Write("<a class='questext' id='ancAny7' href='javascript:SetCheckBox(7, 2)'>")
                Response.Write("" & dtContextInfo.Rows(0).Item("DeptName") & "</a>")
            End If
            Response.Write("&nbsp;</td>")

            '' Vendor
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;<sup id='spnAny2' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<input type='checkbox' name='chkAny2' id='chkAny2' value='1' onclick='SetCheckBox(2, 0)' />&nbsp;")
            Response.Write("<a class='questext' id='ancAny2' href='javascript:SetCheckBox(2, 2)'>")
            Response.Write("" & IIf(blnShowVendor, dtContextInfo.Rows(0).Item("VendorName"), dtContextInfo.Rows(0).Item("CompanyName")) & "</a>")
            Response.Write("&nbsp;</td>")

            '' Production Route
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;Production Route&nbsp;<sup id='spnAny13' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<input type='checkbox' name='chkAny13' id='chkAny13' value='1' onclick='SetCheckBox(13, 0)' />&nbsp;")
            ' Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & ")' class='questext2'>")
            Response.Write("<a class='questext' id='ancAny13' href='javascript:SetCheckBox(13, 2)'>")
            Response.Write("" & dtContextInfo.Rows(0).Item("ProdRouteDescr") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            If blnExtendedDisplay Then
                ' -- Team, Vendor Contact, & LR ----------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                Response.Write("&nbsp;Team&nbsp;<sup id='spnAny8' class='ErrorMessage SmallCaps'></sup></td>")
                Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("<input type='checkbox' name='chkAny8' id='chkAny8' value='1' onclick='SetCheckBox(8, 0)' />&nbsp;")
                ' Response.Write("<a href='javascript:CallForm(" & Chr(34) & "TEM" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("TeamID") & Chr(34) & ")' class='questext2'>")
                Response.Write("<a class='questext' id='ancAny8' href='javascript:SetCheckBox(8, 2)'>")
                Response.Write("" & dtContextInfo.Rows(0).Item("TeamDescr") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                Response.Write("&nbsp;" & IIf(blnShowVendor, "Vendor Contact", "") & "&nbsp;<sup id='spnAny5' class='ErrorMessage SmallCaps'></sup></td>")
                Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("<input type='hidden' name='hdLinked5' id='hdLinked5' value='2' />")
                If blnShowVendor Then
                    Response.Write("<input type='checkbox' name='chkAny5' id='chkAny5' value='1' onclick='SetCheckBox(5, 0)' />&nbsp;")
                    Response.Write("<a class='questext' id='ancAny5' href='javascript:SetCheckBox(5, 2)'>")
                    Response.Write("" & dtContextInfo.Rows(0).Item("VendorContactName") & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                Response.Write("&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02") & "&nbsp;<sup id='spnAny6' class='ErrorMessage SmallCaps'></sup></td>")
                Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("<input type='checkbox' name='chkAny6' id='chkAny6' value='1' onclick='SetCheckBox(6, 0)' />&nbsp;")
                ' Response.Write("<a href='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("LRTeamID") & Chr(34) & ")' class='questext2'>")
                Response.Write("<a class='questext' id='ancAny6' href='javascript:SetCheckBox(6, 2)'>")
                Response.Write("" & dtContextInfo.Rows(0).Item("LRTeam") & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
                ' -----------------------------------------------------------------------------

                ' -- MR, QR, & QPA ------------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                Response.Write("&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01") & "&nbsp;<sup id='spnAny3' class='ErrorMessage SmallCaps'></sup></td>")
                Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("<input type='checkbox' name='chkAny3' id='chkAny3' value='1' onclick='SetCheckBox(3, 0)' />&nbsp;")
                ' Response.Write("<a href='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("MRTeamID") & Chr(34) & ")' class='questext2'>")
                Response.Write("<a class='questext' id='ancAny3' href='javascript:SetCheckBox(3, 2)'>")
                Response.Write("" & dtContextInfo.Rows(0).Item("MRTeam") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                Response.Write("&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03") & "&nbsp;<sup id='spnAny9' class='ErrorMessage SmallCaps'></sup></td>")
                Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("<input type='checkbox' name='chkAny9' id='chkAny9' value='1' onclick='SetCheckBox(9, 0)' />&nbsp;")
                ' Response.Write("<a href='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("QRTeamID") & Chr(34) & ")' class='questext2'>")
                Response.Write("<a class='questext' id='ancAny9' href='javascript:SetCheckBox(9, 2)'>")
                Response.Write("" & dtContextInfo.Rows(0).Item("QRTeam") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                Response.Write("&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"))
                Response.Write("&nbsp;<sup id='spnAny10' class='ErrorMessage SmallCaps'></sup></td>")
                Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("<input type='checkbox' name='chkAny10' id='chkAny10' value='1' onclick='SetCheckBox(10, 0)' />&nbsp;")
                ' Response.Write("<a href='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("QPATeamID") & Chr(34) & ")' class='questext2'>")
                Response.Write("<a class='questext' id='ancAny10' href='javascript:SetCheckBox(10, 2)'>")
                Response.Write("" & dtContextInfo.Rows(0).Item("QPATeam") & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
                ' -----------------------------------------------------------------------------
            End If

            ' -- Delivery Target, Activity Target, & Load Button ------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='top' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;Delivery For&nbsp;<sup id='spnAny11' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='38%' nowrap align='left' valign='top' class='BorderRight BorderBottom'>")
            Response.Write("<input type='checkbox' name='chkAny11' id='chkAny11' value='1' onclick='SetCheckBox(11, 0)' />&nbsp;")
            Response.Write("<a class='questext' id='ancAny11' href='javascript:SetCheckBox(11, 2)'>")
            Response.Write("" & Format(dtContextInfo.Rows(0).Item("DelvTgtDt"), "MMM-yyyy") & "")
            Response.Write("</a>&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='top' class='BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;Target for&nbsp;<sup id='spnAny12' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='28%' nowrap align='left' valign='top' class='BorderRight BorderBottom'>")
            Response.Write("<input type='checkbox' name='chkAny12' id='chkAny12' value='1' onclick='SetCheckBox(12, 0)' />&nbsp;")
            Response.Write("<a class='questext' id='ancAny12' href='javascript:SetCheckBox(12, 2)'>")
            Response.Write("" & Format(dtContextInfo.Rows(0).Item("EstimatedDt"), "MMM-yyyy") & "")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='30%' nowrap colspan='2' align='left' valign='middle' class='BorderRight questext2'>")
            Response.Write("<select id='cboActivityDone' name='cboActivityDone' class='InputNoBorder questext2' style='width:40%;' " _
                  & IIf(intMode > 0, "onchange='SetComboBoxByID(" & Chr(34) & "cboActivityDone" & Chr(34) & "," & Chr(34) & "hdActivityDone" & Chr(34) & "," & Chr(34) & Chr(34) & ");'", " disabled ") & " ></select>")
            Response.Write("<select id='cboActivityStatus' name='cboActivityStatus' class='InputNoBorder questext2' style='width:40%;' " _
                  & IIf(intMode > 0, "onchange='SetComboBoxByID(" & Chr(34) & "cboActivityStatus" & Chr(34) & "," & Chr(34) & "hdActivityStatus" & Chr(34) & "," & Chr(34) & Chr(34) & ");'", " disabled ") & " ></select>")
            Response.Write("<br/>&nbsp;<input type='text' id='txtSearch' name='txtSearch' value='" & strItemSearch & "' class='InputText' style='width:40%; height:18px' />")
            Response.Write("&nbsp;<input type='checkbox' id='chkSearch' name='chkSearch' value='1' " & IIf(blnSeachSelected, "checked", "") & " />")
            Response.Write("<a id='ancSeach' name='ancSeach' href=" & Chr(34) & "javascript:SetCheckBoxByID('chkSearch','',true);" & Chr(34) & " class='questext2'>Discard Other Filter</a>")
            Response.Write("<input type='hidden' id='hdActivityDone' name='hdActivityDone' value='" & Trim(strActivityDone) & "' />")
            Response.Write("<input type='hidden' id='hdActivityStatus' name='hdActivityStatus' value='" & intActivityStatus & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' -- Activity Combo & Load Button ------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;Test Report Status<sup id='spnAny11' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' title='Applicable only for Test Report' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type='checkbox' name='chkAny21' id='chkAny21' value='1' onclick='SetCheckBox(21, 0)' />&nbsp;Valid</br>")
            Response.Write("<input type='checkbox' name='chkAny22' id='chkAny22' value='1' onclick='SetCheckBox(22, 0)' />&nbsp;Expired")
            Response.Write("</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;Activity&nbsp;<sup id='spnAny12' class='ErrorMessage SmallCaps'></sup></td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<select id='cboActivity' name='cboActivity' class='InputNoBorder questext2 Bold' style='width:99%;' " _
                        & IIf(intMode > 0, "onchange='jsChangeActivity();'", " disabled ") & " ></select>")
            Response.Write("</td>")

            Response.Write("<td width='30%' colspan='2' nowrap align='left' valign='top' class='BorderRight BorderBottom ErrorMessage XXSmall'>")
            Response.Write("&nbsp;<input type='button' id='btnLoadTnAJS' name='btnLoadTnAJS' value='Load TnA List' onclick='javascript:LoadTnA()' class='InputButtonBorder XXSmall' style='height:22px; width: 120px; margin-top: 2px; margin-bottom: 4px' />&nbsp;")
            Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Use comma(,) as a separator to search multiple items.&nbsp;")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------
            Response.Write("</table>")

        End Sub
#End Region

#Region " Load TnA Details "
        Protected Sub btnLoadTnA_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnLoadTnA.ServerClick

            ' --- Set User Preferences -------------------------------------------------
            strUserPref = Trim(Request("hdUserPref"))
            FrontObject.SetCollection(CommonFxn.User.UserPreferences, strUserPref, "POTnAWizard")
            CommonFxn.ExecuteQuery("Update UserMaster set POTnAWizard = " & CommonFxn.User.UserPreferences.Item("POTnAWizard") & " Where pUserID = '" & CommonFxn.User.ID & "' ")
            ' --------------------------------------------------------------------------

            ' --- Load TnA Details -----------------------------------------------------
            LoadTnADetails()
            If dtTnADtl.Rows.Count < 1 Then Exit Sub
            ' --------------------------------------------------------------------------

        End Sub
        Private Sub LoadTnADetails()
            Dim intLoop As Integer
            Dim strSql, sSearch, strValue As String

            ' ====== Build Base Query =================================================================
            strSql = " Select POTnA.pRowID As POTnAID, ISNULL(POTnA.ActivityID,'') ActivityID, " & _
                " ISNULL(gd.MainDescr,'') ActivityName, ISNULL(gd.numVal3,0) As ActivityType, ISNULL(gd.numVal6,0) As ActivityStage, " & _
                " POTnA.StartEstimatedDt, POTnA.EstimatedDt, POTnA.ActualDt, POTnA.StartActualDt, POTnA.PlanDt, POTnA.ProdQty, " & _
                " ISNULL(POTnA.SubTeamType, '') As SubTeamType, ISNULL(POTnA.SubTeamID, '') As SubTeamID, ISNULL(stResp.UserName,'') As Responsibility, " & _
                " ISNULL(POTnA.SubTeamMemberID,'') As SubTeamMemberID, ISNULL(sdQR.UserName,'') As SubTeamMemberName, " & _
                " POTnA.Remarks, " & _
                " " & _
                " ActivityDays = ISNULL((CASE WHEN POTnA.StartActualDt IS NOT NULL AND DATEDIFF(dd, POTnA.StartActualDt, POTnA.EstimatedDt) >= 0 " & _
                "                   THEN DATEDIFF(dd, POTnA.StartActualDt, POTnA.EstimatedDt) " & _
                "                   ELSE DATEDIFF(dd, POTnA.StartEstimatedDt, POTnA.EstimatedDt) " & _
                "                END),0), " & _
                " " & _
                " POHdr.pRowID As POID, POHdr.Status As POStatus, POHdr.OrderType, POHdr.ColorID, ISNULL(gmSeason.MainDescr,'') as SeasonDescr," & _
                " ISNULL(GenPOLvl.MainDescr,'') as POLevelDescr, POHdr.IIPONo As IIPONo, POHdr.ReciptDate, " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, " & _
                " POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerName, " & _
                " ISNULL(AssoDept.DeptID,'') As AssoDeptID, ISNULL(gdDept.MainDescr,'') as DeptName, " & _
                " POHdr.VendorID, vend.DisplayName As VendorName, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') as CompanyName, " & _
                " ISNULL(POHdr.MerchID,'') As MerchID, ISNULL(Mer.DisplayName,'') as VendorContactName, " & _
                " ISNULL(POHdr.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, ISNULL(teamCo.UserName,'') as Coordinator, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeamID, ISNULL(stMR.UserName,'') As MRTeam,  " & _
                " ISNULL(POHdr.LRID,'') As LRTeamID,  ISNULL(stLR.UserName,'') As LRTeam, " & _
                " ISNULL(POHdr.QRID,'') As QRTeamID, ISNULL(stQR.UserName,'') As QRTeam, " & _
                " ISNULL(POHdr.QPAID,'') QPATeamID,  ISNULL(stQPA.UserName,'') As QPATeam, " & _
                " " & _
                " POItemHdr.pRowID As POItemHdrID, POItemHdr.Status As POItemStatus, POItemHdr.HotStatus, " & _
                " POItemHdr.ItemSet, ISNULL(setItm.ItemNo,'') As SetItemNo, ISNULL(setItm.ItemBriefDescr,'') As SetItemBriefDescr, " & _
                " ISNULL(gmTheme.MainDescr,'') As SetThemeDescr,  ISNULL(gdHdrColor.MainDescr,'') As SetColorDescr, " & _
                " POItemHdr.CustomerItemRef, POItemHdr.CustomerItemRef2, POItemHdr.CustomerItemDescr, POItemHdr.VendorItemRef, POItemHdr.UPCNo, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt) As ShipTargetDt, " & _
                " POItemHdr.ExFactory, POItemHdr.ExtendedDt, ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)) As LatestDelDt, " & _
                " ISNULL(POItemHdr.ETD, ISNULL(POItemHdr.ExtendedDt, ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))) As ETD, POItemHdr.InStoreDate, POItemHdr.InDCDate, " & _
                " ISNULL(gdShipVia.MainDescr, '') ShipVia, ISNULL(gdShipTerm.MainDescr,'') As ShipmentTerm, " & _
                " ISNULL(gdLoading.MainDescr, '') as PortofLoading, ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, POItemHdr.Destination, " & _
                " " & _
                " POItemDtl.pRowID As POItemDtlID, POItemDtl.ItemID, (POItemHdr.Qty * POItemDtl.QtySet) As OrderQty, POItemDtl.TnARemarks, " & _
                " POItemDtl.StartDt As TnAStartDt, POItemDtl.EndDt As TnAEndDt, " & _
                " itm.ItemNo, ISNULL(itm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(POItemDtl.ColorID,'') As ItemColorID, ISNULL(gdDtlColor.MainDescr,'') As ItemColorDescr, " & _
                " ISNULL(itm.ProdID,'') As ProductID, ISNULL(gdProd.MainDescr,'') As ProductDescr, " & _
                " ISNULL(itm.TnAID,'') As ProdRouteID, ISNULL(TnAMst.ProdRoute,'') As ProdRouteDescr, " & _
                " " & _
                " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode, " & _
                " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, " & _
                " " & _
                " NoOfExtension = (Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "           Where DlyExtn.POItemHdrID = POItemHdr.pRowID), " & _
                " CommentCount = (Select Count(pRowID) From Comment " & _
                "           Where ContextID = POTnA.pRowID And ContextType = '41'), " & _
                " getdate() as SysDt "

            '' --- Extended Filter as per User Preferences, Added by Mohit on 20 Jun 2015 for Indian Inc ----------
            If Val(Mid(strUserPref, 21, 1)) = 0 OrElse Val(Mid(strUserPref, 22, 1)) = 0 Then ' 21, 22 - [Test Report Status] - Valid, Expired; Condition only applicable for [Test Report] Activity
                strSql &= " ,ValidUpTo = (Case When ISNULL(gd.numVal3,0) in (1,7) " & _
                                    "           Then DateDiff(dd, ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.DeliveryDt,ISNULL(POItemHdr.ConfirmDelDt,ISNULL(POItemDtl.EndDt,NULL)))), (Select Max(ValidUpto) From POTnATesting TR1 " & _
                                    "                                       Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                                    "                                       Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                                    "                                       Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                                    "                                       Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                                    "                                       Where PO1.CustomerID = POHdr.CustomerID " & _
                                    " " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                                    "                                           And TR1.TestStatus <> 1 " & _
                                    "                                           And Dtl1.ItemID = POItemDtl.ItemID " & _
                                    "                                           And PoTnA1.ActivityID = PoTnA.ActivityID)) " & _
                                    "   Else 2147483647 " & _
                                    "   End) "
            End If

            strSql &= " From POTnA " & _
                " Inner Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = POTnA.ActivityID " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join UserMaster teamCO On teamCO.pUserID = Team.CoUserID " & _
                " Left Join SubTeamHeader stMR on stMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader stLR on stLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader stQR on stQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader stQPA on stQPA.pRowID = POHdr.QPAID " & _
                " Left Join SubTeamHeader stResp on stResp.pRowID = POTnA.SubTeamID " & _
                " Left Join SubTeamDetail sdQR on sdQR.pRowID = POTnA.SubTeamMemberID " & _
                " Left Join GenMst gdShipTerm On gdShipTerm.pGenRowID = POHdr.ShipmentTerms " & _
                " Left Join GenMst GenPOLvl On GenPOLvl.pGenRowID = POHdr.POLevelID " & _
                " LEFT JOIN GenMst gmSeason ON gmSeason.pGenRowId = POHdr.SeasonId And gmSeason.GenID = '005' " & _
                " " & _
                " Left Join ItemMst setItm on setItm.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst gdHdrColor On gdHdrColor.pGenRowID = POItemHdr.ColorID And gdHdrColor.GenID = '010' " & _
                " Left Join GenMst gdShipVia On gdShipVia.pGenRowID = POItemHdr.ShipModeID " & _
                " Left Join GenMst gdLoading On gdLoading.pGenRowID = POItemHdr.PortofLoadingID " & _
                " Left Join GenMst gdDischarge On gdDischarge.pGenRowID = POItemHdr.PortofDischargeID " & _
                " LEFT JOIN GenMst gmTheme ON gmTheme.pGenRowId = setItm.ThemeID " & _
                " " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner join GenMst gdProd On gdProd.pGenRowID = itm.ProdID  " & _
                " Left join GenMst gdDtlColor On gdDtlColor.pGenRowID = POItemDtl.ColorID And gdDtlColor.GenID = '010' " & _
                " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = itm.TnAID " & _
                " " & _
                " Where (Convert(int, POHdr.Status) <= 20 Or Convert(int, POHdr.Status) >= 70) And POItemHdr.Status <= 20 And POTnA.recEnable=1 " & _
                "       And POTnA.ActivityID = '" & dtContextInfo.Rows(0).Item("ActivityID") & "' " & _
                "       And ISNULL(POTnA.MaterialID,'') = '" & dtContextInfo.Rows(0).Item("MaterialID") & "' " & _
                "       And Convert(int, POHdr.POType) = " & Val(strPOTypeID) & " "
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "

            If Trim(Request("hdActivityDone")) <> "" Then
                strValue = FrontObject.RetrieveInfo("POTnA", "pRowID = '" & Trim(Request("hdActivityDone")) & "'", "ActivityID")
                strSql &= " And POTnA.POItemDtlRowID IN (" & _
                    "               SELECT POTnA1.POItemDtlRowID " & _
                    "               FROM POTnA POTnA1  " & _
                    "               WHERE POTnA1.POItemDtlRowID = POTnA.POItemDtlRowID " & _
                    "                  AND POTnA1.ActivityID = '" & strValue & "' " & _
                    "                  AND POTnA1.ActualDt IS NOT NULL " & _
                    "   ) "
            End If

            ' Pending~2|Completed~7
            ' Not Submitted~1|Submitted, Not Approve~5|Approved~7
            ' Not Started~1|Started, Not Complete~5|Completed~7

            If Val(Request("hdActivityStatus")) > 0 Then
                Select Case Val(Request("hdActivityStatus"))
                    Case 1
                        strSql &= " AND POTnA.StartActualDt IS NULL "

                    Case 5
                        strSql &= " AND POTnA.StartActualDt IS NOT NULL AND POTnA.ActualDt IS NULL  "

                    Case 2, 7
                        strSql &= " AND POTnA.ActualDt IS " & IIf(Val(Request("hdActivityStatus")) > 2, "NOT", "") & " NULL  "
                End Select
            End If

            If Val(Request("chkSearch")) < 1 Then
                ' --- Filter as per User Preferences ---------------------------------------
                If Val(Mid(strUserPref, 1, 1)) = 0 Then         ' 1 - Customer
                    If blnShowCustomer Then
                        strSql &= " And POHdr.CustomerID " & IIf(Trim(dtContextInfo.Rows(0).Item("CustomerID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("CustomerID")) & "' ") & " "
                    Else
                        strSql &= " And POHdr.CompanyID " & IIf(Trim(dtContextInfo.Rows(0).Item("CompanyID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("CompanyID")) & "' ") & " "
                    End If
                End If
                If Val(Mid(strUserPref, 2, 1)) = 0 Then         ' 2 - Vendor
                    If blnShowVendor Then
                        strSql &= " And POHdr.VendorID " & IIf(Trim(dtContextInfo.Rows(0).Item("VendorID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("VendorID")) & "' ") & " "
                    Else
                        strSql &= " And POHdr.CompanyID " & IIf(Trim(dtContextInfo.Rows(0).Item("CompanyID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("CompanyID")) & "' ") & " "
                    End If
                End If
                If blnShowCustomer And Val(Mid(strUserPref, 4, 1)) = 0 Then         ' 4 - Buyer
                    strSql &= " And POHdr.BuyerID " & IIf(Trim(dtContextInfo.Rows(0).Item("BuyerID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("BuyerID")) & "' ") & " "
                End If
                If blnShowCustomer And Val(Mid(strUserPref, 7, 1)) = 0 Then         ' 7 - Customer Department
                    strSql &= " And AssoDept.DeptID " & IIf(Trim(dtContextInfo.Rows(0).Item("DeptID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("DeptID")) & "' ") & " "
                End If

                If Val(Mid(strUserPref, 16, 1)) = 0 Then         ' 16 - PO No.
                    strSql &= " And POHdr.pRowID = '" & Trim(dtContextInfo.Rows(0).Item("POID")) & "' "
                End If
                If Val(Mid(strUserPref, 17, 1)) = 0 Then         ' 17 - Customer Reference No.
                    If blnShowCustomer And Trim(dtContextInfo.Rows(0).Item("CustomerItemRef")) <> "" Then
                        strSql &= " And POItemHdr.CustomerItemRef = '" & Trim(dtContextInfo.Rows(0).Item("CustomerItemRef")) & "' "
                    ElseIf blnShowVendor And Trim(dtContextInfo.Rows(0).Item("VendorItemRef")) <> "" Then
                        strSql &= " And POItemHdr.CustomerItemRef = '" & Trim(dtContextInfo.Rows(0).Item("VendorItemRef")) & "' "
                    Else
                        strSql &= " And POItemDtl.ItemID = '" & Trim(dtContextInfo.Rows(0).Item("ItemID")) & "' "
                    End If
                End If
                If Val(Mid(strUserPref, 20, 1)) = 0 Then         ' 20 - Item ID
                    strSql &= " And POItemDtl.ItemID = '" & Trim(dtContextInfo.Rows(0).Item("ItemID")) & "' "
                End If

                If Val(Mid(strUserPref, 14, 1)) = 0 Then         ' 14 - Product
                    strSql &= " And itm.ProdID " & IIf(Trim(dtContextInfo.Rows(0).Item("ProductID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("ProductID")) & "' ") & " "
                End If

                If Val(Mid(strUserPref, 15, 1)) = 0 Then         ' 15 - Season
                    strSql &= " And POHdr.SeasonID " & IIf(Trim(dtContextInfo.Rows(0).Item("SeasonID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("SeasonID")) & "' ") & " "
                End If

                If Val(Mid(strUserPref, 18, 1)) = 0 And Trim(dtContextInfo.Rows(0).Item("IsColor")) > 0 Then         ' 18 - Color
                    strSql &= " And POItemDtl.ColorID " & IIf(Trim(dtContextInfo.Rows(0).Item("ItemColorID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("ItemColorID")) & "' ") & " "
                End If

                If Val(Mid(strUserPref, 19, 1)) = 0 Then         ' 19 - Theme
                    strSql &= " And setItm.ThemeID " & IIf(Trim(dtContextInfo.Rows(0).Item("ThemeID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("ThemeID")) & "' ") & " "
                End If
                If Val(Mid(strUserPref, 13, 1)) = 0 Then         ' 13 - Production Route
                    strSql &= " And itm.TnAID " & IIf(Trim(dtContextInfo.Rows(0).Item("ProdRouteID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("ProdRouteID")) & "' ") & " "
                End If

                If Val(Mid(strUserPref, 11, 1)) = 0 Then         ' 11 - Month of Latest Delivery Target Date
                    strSql &= " And " _
                        & " (DatePart(yy, ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))) * 100) + DatePart(mm, ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))) " _
                        & " = " & ((dtContextInfo.Rows(0).Item("DelvTgtDt").Year * 100) + dtContextInfo.Rows(0).Item("DelvTgtDt").Month) & " "
                End If
                If Val(Mid(strUserPref, 12, 1)) = 0 Then         ' 12 - Month of Activity Target Date
                    strSql &= " And " _
                        & " (DatePart(yy, POTnA.EstimatedDt) * 100) + DatePart(mm, POTnA.EstimatedDt) " _
                        & " = " & ((dtContextInfo.Rows(0).Item("EstimatedDt").Year * 100) + dtContextInfo.Rows(0).Item("EstimatedDt").Month) & " "
                End If
                ' --------------------------------------------------------------------------

                ' --- Extended Filter as per User Preferences ------------------------------
                If blnExtendedDisplay Then
                    If blnShowVendor And Val(Mid(strUserPref, 5, 1)) = 0 Then         ' 5 - Vendor Contact
                        strSql &= " And POHdr.MerchID " & IIf(Trim(dtContextInfo.Rows(0).Item("MerchID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("MerchID")) & "' ") & " "
                    End If
                    If Val(Mid(strUserPref, 8, 1)) = 0 Then         ' 8 - Team
                        strSql &= " And POHdr.TeamID " & IIf(Trim(dtContextInfo.Rows(0).Item("TeamID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("TeamID")) & "' ") & " "
                    End If
                    If Val(Mid(strUserPref, 3, 1)) = 0 Then         ' 3 - MR
                        strSql &= " And POHdr.MRTeam " & IIf(Trim(dtContextInfo.Rows(0).Item("MRTeamID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("MRTeamID")) & "' ") & " "
                    End If
                    If Val(Mid(strUserPref, 6, 1)) = 0 Then         ' 6 - LR
                        strSql &= " And POHdr.LRID " & IIf(Trim(dtContextInfo.Rows(0).Item("LRTeamID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("LRTeamID")) & "' ") & " "
                    End If
                    If Val(Mid(strUserPref, 9, 1)) = 0 Then         ' 9 - QR
                        strSql &= " And POHdr.QRID " & IIf(Trim(dtContextInfo.Rows(0).Item("QRTeamID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("QRTeamID")) & "' ") & " "
                    End If
                    If Val(Mid(strUserPref, 10, 1)) = 0 Then         ' 10 - QPA
                        strSql &= " And POHdr.QPAID " & IIf(Trim(dtContextInfo.Rows(0).Item("QPATeamID")) = "", " is null ", " = '" & Trim(dtContextInfo.Rows(0).Item("QPATeamID")) & "' ") & " "
                    End If
                End If
                ' --------------------------------------------------------------------------
            End If

            '' --- Extended Filter as per User Preferences, Added by Mohit on 20 Jun 2015 for Indian Inc ----------
            'If Val(Mid(strUserPref, 21, 1)) = 0 Xor Val(Mid(strUserPref, 22, 1)) = 0 Then   ' 21, 22 - [Test Report Status] - Valid, Expired; Condition only applicable for [Test Report] Activity
            '    strSql &= " And 1 = (Case When ISNULL(gd.numVal3,0) in (1,7) " & _
            '        "                       Then (Case When DateDiff(dd, GetDate(), (Select Max(ValidUpto) From POTnATesting TR1 " & _
            '        "                                       Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
            '        "                                       Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
            '        "                                       Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
            '        "                                       Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
            '        "                                       Where PO1.CustomerID = POHdr.CustomerID " & _
            '        "                                           And TR1.TestStatus <> 1 " & _
            '        "                                           And Dtl1.ItemID = POItemDtl.ItemID " & _
            '        "                                           And PoTnA1.ActivityID = PoTnA.ActivityID) )  " & IIf(Val(Mid(strUserPref, 21, 1)) = 0, ">=0", "<0") & " " & _
            '        "                               Then 1 Else 0 End)" & _
            '        "                       Else 1 " & _
            '        "               End) "
            'End If
            '' --------------------------------------------------------------------------


            ' --- Extended Filter as per User Preferences ------------------------------
            sSearch = Trim(Request("txtSearch"))
            If Trim(sSearch) <> "" Then
                sSearch = Replace(Trim(sSearch), "'", "''")
                strSql &= " AND ( POItemHdr.CustomerItemRef in ('" & Replace(sSearch, ",", "','") & "') " & _
                    "               OR POItemHdr.CustomerItemRef2 in ('" & Replace(sSearch, ",", "','") & "') " & _
                    "               OR POItemHdr.VendorItemRef in ('" & Replace(sSearch, ",", "','") & "') " & _
                    "               OR setItm.IntroCode in('" & Replace(sSearch, ",", "','") & "') " & _
                    "               OR setItm.IntroCode2 in('" & Replace(sSearch, ",", "','") & "') " & _
                    "               OR setItm.ItemBriefDescr in('" & Replace(sSearch, ",", "','") & "') " & _
                    "               OR Itm.IntroCode in('" & Replace(sSearch, ",", "','") & "') " & _
                    "               OR Itm.IntroCode2 in('" & Replace(sSearch, ",", "','") & "') " & _
                    "               OR Itm.ItemBriefDescr in('" & Replace(sSearch, ",", "','") & "') " & _
                    "           ) "
            End If
            ' --------------------------------------------------------------------------
            ' =========================================================================================

            ' ------- Load TnA Details -------------------------------------------------
            strSql = "Select tbl.* from (" & strSql & ") tbl Where 1=1 /* tbl.TeamMode > 0 */ "

            '' --- Extended Filter as per User Preferences, Added by Mohit on 20 Jun 2015 for Indian Inc ----------
            If Val(Mid(strUserPref, 21, 1)) = 0 OrElse Val(Mid(strUserPref, 22, 1)) = 0 Then        ' 21, 22 - [Test Report Status] - Valid, Expired; Condition only applicable for [Test Report] Activity
                strSql &= " And 1 = (Case When tbl.ValidUpTo = 2147483647 Then 1 "                '2147483647 is used for Activities other than Test Report
                strSql &= " " & IIf(Val(Mid(strUserPref, 21, 1)) = 0, "When tbl.ValidUpTo >= 0  Then 1", "") & _
                " " & IIf(Val(Mid(strUserPref, 22, 1)) = 0, "When tbl.ValidUpTo < 0  Then 1", "") & _
                "               Else 0 End)"
            End If

            If Trim(sSearch) <> "" Then
                strSql &= " ORDER BY tbl.setItemBriefDescr, tbl.CustomerItemRef "
            Else
                strSql &= " ORDER BY tbl.BuyerPONo, tbl.POID, tbl.CustomerItemRef, tbl.ItemID, tbl.POItemHdrID, tbl.POItemDtlID, tbl.POTnAID "
            End If
            ' --------------------------------------------------------------------------
            ' ------- Load Logged-in User's Team ---------------------------------------
            ' Load User's Team String
            strSql &= "     " & Chr(253) & "        " & _
                " Select SubTeamID from UserTeams Where UserID = '" & CommonFxn.User.ID & "' Group by SubTeamID "
            ' --------------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            dtTnADtl = Dataset.Tables(0)
            ' =========================================================================================

            '--- Build User Team String -------------------------------------------------
            strUserTeam = ""
            For intLoop = 0 To Dataset.Tables(1).Rows.Count - 1
                strUserTeam &= "|" & Dataset.Tables(1).Rows(intLoop).Item("SubTeamID") & "|"
            Next
            '----------------------------------------------------------------------------
        End Sub
        Private Sub LoadTnADetailsOld()
            'Dim intLoop As Int16
            'Dim strSql As String

            '' ------- Load TnA Details --------------------------------------
            'strSql = " Select POTnA.pRowID As TnAID, POTnA.POItemDtlRowID, POItemHdr.pRowID As POItemHdrRowID, POHdr.pRowID As POID, " & _
            '    " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(DtlItm.ItemDescr,'') As ItemDescr, " & _
            '    " POItemHdr.ItemSet, ISNULL(HdrItm.ItemNo,'') As SetItemNo, " & _
            '    " POItemHdr.CustomerItemRef, POItemHdr.CustomerItemDescr, " & _
            '    " ISNULL(POItemDtl.ColorID,'') As ItemColorID, ISNULL(gdDtlColor.MainDescr,'') As ItemColorDescr, " & _
            '    " ISNULL(POItemHdr.ColorID,'') As SetColorID, ISNULL(gdHdrColor.MainDescr,'') As SetColorDescr, " & _
            '    " POTnA.StartEstimatedDt, POTnA.EstimatedDt, POTnA.StartActualDt, POTnA.ActualDt, " & _
            '    " POHdr.Status as POStatus, POItemHdr.Status As POItemStatus, POHdr.OrderType, " & _
            '    " ISNULL(POTnA.SubTeamType, '') As SubTeamType, ISNULL(POTnA.SubTeamID, '') As SubTeamID, " & _
            '    " ISNULL(stResp.UserName,'') As Responsibility, " & _
            '    " POItemDtl.StartDt, POItemDtl.EndDt as EndDt, POItemDtl.TnARemarks, " & _
            '    " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
            '    " '" & Trim(dtContextInfo.Rows(0).Item("TeamMode")) & "' As TeamMode, " & _
            '    " CommentCount = (Select Count(pRowID) From Comment " & _
            '    "           Where ContextID = POTnA.pRowID And ContextType = '41') " & _
            '    " From POTnA " & _
            '    " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            '    " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            '    " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            '    " Left Join ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID  " & _
            '    " Left Join ItemMst HdrItm On HdrItm.pRowID = POItemHdr.ItemID  " & _
            '    " Left join GenMst gdDtlColor On gdDtlColor.pGenRowID = POItemDtl.ColorID And gdDtlColor.GenID = '010' " & _
            '    " Left join GenMst gdHdrColor On gdHdrColor.pGenRowID = POItemHdr.ColorID And gdHdrColor.GenID = '010' " & _
            '    " Left Join SubTeamHeader stResp on stResp.pRowID = POTnA.SubTeamID " & _
            '    " Where POHdr.pRowID = '" & Trim(dtContextInfo.Rows(0).Item("POID")) & "' " & _
            '    "       And POTnA.ActivityID = '" & Trim(dtContextInfo.Rows(0).Item("ActivityID")) & "' " & _
            '    "       And Convert(int, POHdr.Status) <= 20 And POItemHdr.Status <= 20 " & _
            '    " Order by POItemDtl.ItemID, POItemHdr.pRowID "

            '' Load User's Team String
            'strSql &= "     " & Chr(253) & "        " & _
            '    " Select SubTeamID from UserTeams Where UserID = '" & CommonFxn.User.ID & "' Group by SubTeamID "
            'Dataset = CommonFxn.GetData(strSql)
            'dtTnADtl = Dataset.Tables(0)
            'If dtTnADtl.Rows.Count < 1 Then Exit Sub
            ''----------------------------------------------------------------------------

            ''--- Build User Team String -------------------------------------------------
            'strUserTeam = ""
            'For intLoop = 0 To Dataset.Tables(1).Rows.Count - 1
            '    strUserTeam &= "|" & Dataset.Tables(1).Rows(intLoop).Item("SubTeamID") & "|"
            'Next
            ''----------------------------------------------------------------------------
        End Sub
        Public Sub DisplayTnADetails()
            If IsNothing(dtTnADtl) Then Exit Sub
            If dtTnADtl.Rows.Count < 1 Then Exit Sub

            Dim iColumnDescription, iColumnContent As Integer
            Dim blnShowItemBriefDescr, blnShowTheme, blnShowSeason, blnShowSubTeamMember, blnReasonRejection As Boolean
            Dim i, intResponsibilityCount, intTargetCount, intUpdateCount, intRemoveCount, intTargetDateRule, intCanTargetBeyondEndDate, intNACount As Integer
            Dim blnIsTnAOwner, blnCanTarget, blnCanActual, blnCanResubmit, blnCanRemove, bVal, blnNotApplicable As Boolean
            Dim strPOID, strToolTip, strPOToolTip, strItemBody, strItemRef, strPORef, strValue, strValue2 As String
            Dim dtMaxTargetDt As Date


            blnShowSeason = dtTnADtl.Select("ISNULL(SeasonDescr,'') <> '' ").Length > 0
            blnShowItemBriefDescr = dtTnADtl.Select("ISNULL(setItemBriefDescr,'') <> '' ").Length > 0
            blnShowTheme = dtTnADtl.Select("ISNULL(SetThemeDescr,'') <> '' ").Length > 0
            blnReasonRejection = intActivityType = 2 Or Mid(dtContextInfo.Rows(0).Item("ActivityID"), 1, 3) = "SYS"
            blnShowSubTeamMember = Mid(dtContextInfo.Rows(0).Item("ActivityID"), 1, 3) = "SYS" Or Val(dtContextInfo.Rows(0).Item("CheckListCount")) > 0

            blnCanResubmit = False
            If blnActual AndAlso intActivityType = 2 Then
                blnCanResubmit = dtTnADtl.Select("StartActualDt is not null And ActualDt is null").Length > 0
            End If

            intResponsibilityCount = dtTnADtl.DefaultView.ToTable(True, "QRTeamID").Rows.Count

            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            ' -- Column Headers - Row 1 ---------------------------------------------------
            iColumnDescription = 0 : iColumnContent = 0
            Response.Write("<tr>")

            iColumnDescription += 1 : Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite NinePX Bold'>Sr.<br />No.</td>")

            If Val(Mid(strUserPref, 16, 1)) > 0 Then
                iColumnDescription += 3 : Response.Write("<td rowspan='2' colspan='3' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>PO No.</td>")
                If blnShowSeason Then iColumnDescription += 1 : Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>Season</td>")
            End If
            iColumnDescription += 4 : Response.Write("<td rowspan='2' colspan='4' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & "</td>")
            iColumnDescription += 1 : Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>Item<br />Description</td>")
            iColumnDescription += 1 : Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>Order<br />Quantity</td>")
            If blnShowItemBriefDescr Then iColumnDescription += 1 : Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "</td>")
            If blnShowTheme Then iColumnDescription += 1 : Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "</td>")

            iColumnDescription += 2 : Response.Write("<td rowspan='2' colspan='2' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "</td>")
            iColumnDescription += 1 : Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>TnA<br />End<br />Date</td>")

            iColumnDescription += 1 : Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>Select</td>")

            '' Target Dates
            If InStr("__2__3__", "_" & intActivityType & "_") > 0 Then
                iColumnContent += 1 : Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>" & IIf(intActivityType = 2, "Submission", "Start") & "<br />Target Date</td>")
            End If
            iColumnContent += 1 : Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>" & IIf(intActivityType = 2, "Approval<br />", IIf(intActivityType = 3, "End<br />", "")) & "Target Date</td>")

            '' Target Revision Remarks
            If blnTarget Then iColumnContent += 2 : Response.Write("<td nowrap " & IIf(blnReasonRejection, "colspan='2'", "") & " align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>Reason</td>")

            '' Plan Date
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>Plan Date</td>")

            '' Actual Dates
            If InStr("__2__3__", "_" & intActivityType & "_") > 0 Then
                iColumnContent += 1 : Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>" & IIf(intActivityType = 2, "Submission", "Start") & "<br />Actual Date</td>")
                If blnCanResubmit Then
                    iColumnContent += 1 : Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>Resubmit</td>")
                End If
            End If
            iColumnContent += 1 : Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>" & IIf(intActivityType = 2, "Approval<br />", IIf(intActivityType = 3, "End<br />", "")) & "Actual Date</td>")

            '' Responsibility
            iColumnContent += 1 : Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>Responsibility</td>")

            '' Inspector
            If blnShowSubTeamMember Then iColumnContent += 1 : Response.Write("<td rnowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>Inspector</td>")

            '' Remarks
            iColumnContent += IIf(intActivityType = 3, 2, 1)
            Response.Write("<td " & IIf(intActivityType = 3, "colspan='2'", "") & " nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>Remarks</td>")

            '' Remove
            iColumnContent += 1 : Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite NinePX Bold'>Remove</td>")

            '' Not Applicable
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver NinePX Bold'>Not Applicable</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Column Headers - Row 2 ---------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
            If blnTarget Or blnActual Then
                Response.Write("<input type='checkbox' name='chkAll' id='chkAll' " & IIf(dtTnADtl.Rows.Count > 1, "", "disabled") & " value='1' onclick='OnChkUpdateAll()' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            '' Start Target Date
            If InStr("__2__3__", "_" & intActivityType & "_") > 0 Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
                If blnTarget Then
                    Response.Write(FrontObject.GetC1DateTextHTML("txtStartTDate", "hdStartTDate", "", , , , , , "SetHdrDate(" & Chr(34) & "StartTDate" & Chr(34) & ", " & Chr(34) & "StartEstimated" & Chr(34) & ", 1)", , , , "questext2 silver"))
                    Response.Write("<input type='hidden' name='hdStartTDate2' id='hdStartTDate2' value='' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
            End If

            '' Target Date
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
            If blnTarget Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtTDate", "hdTDate", "", , , , , , "SetHdrDate(" & Chr(34) & "TDate" & Chr(34) & ", " & Chr(34) & "Estimated" & Chr(34) & ", 0)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' name='hdTDate2' id='hdTDate2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            '' Target Revision Rejection
            If blnTarget And blnReasonRejection Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
                Response.Write("<input type='checkbox' name='txtARevisionAsRejected' id='txtARevisionAsRejected' " & IIf(dtTnADtl.Rows.Count > 1, "", "disabled") & " value='1' onclick='SetHdrDate(" & Chr(34) & "ARevisionAsRejected" & Chr(34) & ", " & Chr(34) & "RevisionAsRejected" & Chr(34) & ", 20)' />")
                Response.Write("</td>")
            End If

            '' Target Revision Remarks
            If blnTarget Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
                Response.Write("<input type='text' id='txtARevisionReason' name='txtARevisionReason' class='InputBorder NinePX silver' style='width:99%' value = '' onchange='SetHdrDate(" & Chr(34) & "ARevisionReason" & Chr(34) & ", " & Chr(34) & "RevisionReason" & Chr(34) & ", 21)' maxlength=2000 />")
                Response.Write("<input type='hidden' name='hdARevisionReason2' id='hdARevisionReason2' value='' />")
                Response.Write("</td>")
            End If

            '' Plan Date
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
            If blnTarget Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtTPlanDt", "hdTPlanDt", "", , , , , , "SetHdrDate(" & Chr(34) & "TPlanDt" & Chr(34) & ", " & Chr(34) & "PlanDt" & Chr(34) & ", 16)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' name='hdTPlanDt2' id='hdTPlanDt2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            '' Start Actual Date
            If InStr("__2__3__", "_" & intActivityType & "_") > 0 Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
                If blnActual Then
                    Response.Write(FrontObject.GetC1DateTextHTML("txtStartADate", "hdStartADate", strActaulDt, , , , , , "SetHdrDate(" & Chr(34) & "StartADate" & Chr(34) & ", " & Chr(34) & "StartActual" & Chr(34) & ", 11)", , , , "questext2 silver"))
                    Response.Write("<input type='hidden' name='hdStartADate2' id='hdStartADate2' value='' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                If blnCanResubmit Then
                    Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
                    Response.Write("<input type='checkbox' name='txtAResubmitStartActualDt' id='txtAResubmitStartActualDt' " & IIf(dtTnADtl.Rows.Count > 1, "", "disabled") & " value='1' onclick='SetHdrDate(" & Chr(34) & "AResubmitStartActualDt" & Chr(34) & ", " & Chr(34) & "ResubmitStartActualDt" & Chr(34) & ", 22)' />")
                    Response.Write("</td>")
                End If
            End If

            '' Actual Date
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
            If blnActual Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtADate", "hdADate", strActaulDt, , , , , , "SetHdrDate(" & Chr(34) & "ADate" & Chr(34) & ", " & Chr(34) & "Actual" & Chr(34) & ", 10)", , , , "questext2 silver"))
                Response.Write("<input type='hidden' name='hdADate2' id='hdADate2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            '' Inspector
            If blnShowSubTeamMember Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
                If blnTarget And intResponsibilityCount < 2 Then
                    Response.Write("<input type='hidden' name='hdASubTeamMemberID' id='hdASubTeamMemberID' value='' />")
                    Response.Write("<input type='button' name='btnASubTeamMemberID' id='btnASubTeamMemberID' value='' onclick='SetHdrHelp(" & Chr(34) & "SubTeamMember" & Chr(34) & ", 26)' style='width:0px;height:0px;display:none' />")
                    Response.Write("<input type='text' name='txtASubTeamMemberDs' id = 'txtASubTeamMemberDs' value = '' " & _
                         " readonly class='InputNoBorder questext2' style='width:80px; height: 16px; background-color: transparent' />")

                    strValue = "jsOpenHelp(" & Chr(34) & "349" & Chr(34) & ", " & Chr(34) & "txtASubTeamMemberDs" & Chr(34) & ", " _
                        & " " & Chr(34) & "hdASubTeamMemberID" & Chr(34) & ", " & Chr(34) & "btnASubTeamMemberID" & Chr(34) & ", " _
                        & " " & Chr(34) & "d.SubTeamHdrID = '" & Trim(dtContextInfo.Rows(0).Item("QRTeamID")) & "' And um.recEnable > 0 " & Chr(34) & ")"
                    Response.Write("<img style='cursor: pointer' alt='Select Inspector' name='imgSubTeamMemberID' id='imgSubTeamMemberID' " & _
                        " onclick='" & Replace(strValue, "'", ")Q(") & "' " & _
                        " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
            End If

            '' Remarks
            Response.Write("<td " & IIf(intActivityType = 3, "colspan='2'", "") & " nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
            If (blnTarget Or blnActual) Then
                Response.Write("<input type='text' id='txtARemarks' name='txtARemarks' class='InputBorder NinePX silver' style='width:99%' value = '' onchange='SetHdrDate(" & Chr(34) & "ARemarks" & Chr(34) & ", " & Chr(34) & "ActivityRemarks" & Chr(34) & ", 30)' maxlength=2000 />")
                Response.Write("<input type='hidden' name='hdARemarks2' id='hdARemarks2' value='' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            '' Remove
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite NinePX Bold'>")
            Response.Write("<input type='checkbox' name='chkRemAll' id='chkRemAll' " & IIf(dtTnADtl.Rows.Count > 1, "", "disabled") & " value='1' onclick='OnChkRemoveAll()' />")
            Response.Write("</td>")

            '' Not Applicable
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver NinePX Bold'>")
            Response.Write("<input type='checkbox' name='chkNAAll' id='chkNAAll' " & IIf(dtTnADtl.Rows.Count > 1, "", "disabled") & " value='1' onclick='OnChkNotApplicableAll()' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Display TnA Details ------------------------------------------------------
            intUpdateCount = 0 : intRemoveCount = 0 : intNACount = 0 : strPOID = "" : strToolTip = ""
            intTargetDateRule = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53"))

            For i = 0 To dtTnADtl.Rows.Count - 1
                If True Then ' dtTnADtl.Rows(i).Item("TeamMode") > 0 Then
                    blnIsTnAOwner = dtTnADtl.Rows(i).Item("IsTnAOwner") > 0

                    blnCanActual = blnActual AndAlso InStr(strUserTeam, "|" & dtTnADtl.Rows(i).Item("SubTeamID") & "|") > 0 _
                        AndAlso Val(dtTnADtl.Rows(i).Item("POItemStatus")) < 20 _
                        AndAlso Val(dtTnADtl.Rows(i).Item("POStatus")) = IIf(IsPOApprovalEnabled, 70, 0)

                    ' Do not check comment count condition in case of [CommonFxn.GetValidationValue(100) = 1] for Indian Inc - by Mohit on 22 jan 2016
                    blnCanRemove = blnTarget AndAlso IIf(CommonFxn.GetValidationValue(100) = 1, 0, Trim(dtTnADtl.Rows(i).Item("CommentCount"))) = 0 _
                        AndAlso blnIsTnAOwner AndAlso IsDBNull(dtTnADtl.Rows(i).Item("ActualDt")) _
                        AndAlso dtTnADtl.Rows(i).Item("ProdQty") <= 0 _
                        AndAlso Val(dtTnADtl.Rows(i).Item("POItemStatus")) <= 20 _
                        AndAlso (Val(dtTnADtl.Rows(i).Item("POStatus")) = 20 Or Val(dtTnADtl.Rows(i).Item("POStatus")) = IIf(IsPOApprovalEnabled, 70, 0))

                    blnNotApplicable = blnTarget AndAlso IIf(CommonFxn.GetValidationValue(100) = 1, 0, Trim(dtTnADtl.Rows(i).Item("CommentCount"))) = 0 _
                        AndAlso (blnIsTnAOwner OrElse ((CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "012")) AndAlso InStr(strUserTeam, "|" & dtTnADtl.Rows(i).Item("SubTeamID") & "|") > 0)) _
                        AndAlso IsDBNull(dtTnADtl.Rows(i).Item("ActualDt")) _
                        AndAlso dtTnADtl.Rows(i).Item("ProdQty") <= 0 _
                        AndAlso Val(dtTnADtl.Rows(i).Item("POItemStatus")) <= 20 _
                        AndAlso (Val(dtTnADtl.Rows(i).Item("POStatus")) = 20 Or Val(dtTnADtl.Rows(i).Item("POStatus")) = IIf(IsPOApprovalEnabled, 70, 0))

                    blnCanTarget = blnTarget AndAlso IsDBNull(dtTnADtl.Rows(i).Item("ActualDt")) _
                        AndAlso (blnIsTnAOwner OrElse InStr(strUserTeam, "|" & dtTnADtl.Rows(i).Item("SubTeamID") & "|") > 0) _
                        AndAlso Val(dtTnADtl.Rows(i).Item("POItemStatus")) <= 20 _
                        AndAlso (Val(dtTnADtl.Rows(i).Item("POStatus")) = 20 Or Val(dtTnADtl.Rows(i).Item("POStatus")) = IIf(IsPOApprovalEnabled, 70, 0))

                    If blnCanTarget Then intTargetCount += 1
                    If blnCanTarget Or blnCanActual Then intUpdateCount += 1
                    If blnCanRemove Then intRemoveCount += 1

                    If Val(dtTnADtl.Rows(i).Item("ActivityStage")) < 5 Then
                        intCanTargetBeyondEndDate = intTargetDateRule
                        If blnIsTnAOwner And intCanTargetBeyondEndDate < 1 Then intCanTargetBeyondEndDate = 1
                    Else : intCanTargetBeyondEndDate = 3
                    End If

                    If intCanTargetBeyondEndDate < 1 And Not IsDBNull(dtTnADtl.Rows(i).Item("TnAEndDt")) Then
                        dtMaxTargetDt = dtTnADtl.Rows(i).Item("TnAEndDt")
                    ElseIf intCanTargetBeyondEndDate < 2 And Not IsDBNull(dtTnADtl.Rows(i).Item("ExtendedDt")) Then
                        dtMaxTargetDt = dtTnADtl.Rows(i).Item("ExtendedDt")
                    ElseIf intCanTargetBeyondEndDate < 2 And Not IsDBNull(dtTnADtl.Rows(i).Item("ConfirmDelDt")) Then
                        dtMaxTargetDt = dtTnADtl.Rows(i).Item("ConfirmDelDt")
                    ElseIf intCanTargetBeyondEndDate < 3 And Not IsDBNull(dtTnADtl.Rows(i).Item("ETD")) Then
                        dtMaxTargetDt = dtTnADtl.Rows(i).Item("ETD")
                    Else
                        dtMaxTargetDt = Now.AddYears(100)
                    End If

                    Response.Write("<tr>")
                    ' Sr. No.
                    Response.Write("<td width='2%' align='right' nowrap valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>")
                    Response.Write("" & Format(i + 1, "0") & ".")
                    Response.Write("&nbsp;</td>")

                    ' PO ToolTip
                    strPORef = "" : strItemBody = ""
                    If Trim(dtTnADtl.Rows(i).Item("BuyerPONo")) <> "" Then
                        strPORef = Trim(dtTnADtl.Rows(i).Item("BuyerPONo"))
                    Else
                        strPORef = FrontObject.removeZeros(dtTnADtl.Rows(i).Item("POID"), 3)
                    End If
                    If Trim(dtTnADtl.Rows(i).Item("BuyerPONo")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("BuyerPONo")), "'", "&#039;") & "<br />"
                    If Not IsDBNull(dtTnADtl.Rows(i).Item("BuyerPODt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " Date:</b> " & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("BuyerPODt")) & "<br />"
                    strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21"))) & ":</b> " & Trim(dtTnADtl.Rows(i).Item("IIPONo")) & "<br />"
                    If Not IsDBNull(dtTnADtl.Rows(i).Item("ReciptDate")) Then strItemBody &= "<b>" & IIf(Val(strPOTypeID) > 50, "Issued", "Received") & " On:</b> " & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ReciptDate")) & "<br />"
                    strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(dtTnADtl.Rows(i).Item("POID"), 3) & "<br />"
                    If dtTnADtl.Rows(i).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtTnADtl.Rows(i).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                    If dtTnADtl.Rows(i).Item("ColorID") < 2 Then strItemBody &= " PO Color is <b>" & IIf(dtTnADtl.Rows(i).Item("ColorID") = 0, "Red", "Yellow") & "</b><br />"
                    If Trim(dtTnADtl.Rows(i).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Trim(dtTnADtl.Rows(i).Item("POLevelDescr")) & "<br />"
                    If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("CustomerName")) <> "" Then strItemBody &= "<b>Customer:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("CustomerName")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("BuyerName")) <> "" Then strItemBody &= "<b>Buyer:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("BuyerName")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("DeptName")) <> "" Then strItemBody &= "<b>Department:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("DeptName")), "'", "&#039;") & "<br />"
                    If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("VendorName")) <> "" Then strItemBody &= "<b>Vendor:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("VendorName")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("VendorContactName")) <> "" Then strItemBody &= "<b>Vendor Contact:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("VendorContactName")), "'", "&#039;") & "<br />"
                    If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("TeamDescr")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & ":</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("TeamDescr")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("Coordinator")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & ":</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("Coordinator")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("MRTeam")) <> "" Then strItemBody &= "<b>MR:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("MRTeam")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("QRTeam")) <> "" Then strItemBody &= "<b>QR:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("QRTeam")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("LRTeam")) <> "" Then strItemBody &= "<b>LR:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("LRTeam")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("QPATeam")) <> "" Then strItemBody &= "<b>QPA:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("QPATeam")), "'", "&#039;") & "<br />"

                    strPOToolTip = ""
                    If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                        strPOToolTip = "title='header=[" & Replace(Trim(strPORef), "'", "&#039;") & "&nbsp;" _
                            & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtTnADtl.Rows(i).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</sup>" _
                            & "] " _
                            & "body=[<span>" & strItemBody & "</span>]'"
                    End If

                    If Val(Mid(strUserPref, 16, 1)) > 0 Then
                        ' PO Status
                        Response.Write("<td width='1%' align='left' valign='top' class='" & IIf(Trim(dtTnADtl.Rows(i).Item("POID")) = Trim(strPOID), "", "BorderTop") & " questext2' " & strPOToolTip & ">")
                        If dtTnADtl.Rows(i).Item("POStatus") > 0 And Trim(dtTnADtl.Rows(i).Item("POID")) <> Trim(strPOID) Then

                            strValue = FrontObject.PurchaseOrderStatus(Val(dtTnADtl.Rows(i).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                            strValue2 = FrontObject.PurchaseOrderStatus(Val(dtTnADtl.Rows(i).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                            Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                        Else
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        ' PO No.
                        Response.Write("<td width='22%' align='left' valign='top' class='BorderRight " & IIf(Trim(dtTnADtl.Rows(i).Item("POID")) = Trim(strPOID), "", "BorderTop") & " questext2' " & strPOToolTip & ">")
                        If Trim(dtTnADtl.Rows(i).Item("POID")) <> Trim(strPOID) Then
                            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POID") & Chr(34) & ")' class='questions'>")
                            Response.Write("" & strPORef & "")
                        End If
                        Response.Write("</a>&nbsp;</td>")

                        ' PO Date
                        Response.Write("<td width='22%' align='left' valign='top' class='BorderRight " & IIf(Trim(dtTnADtl.Rows(i).Item("POID")) = Trim(strPOID), "", "BorderTop") & " questext2' " & strPOToolTip & ">")
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POID") & Chr(34) & ")' class='questions'>")
                        If Trim(dtTnADtl.Rows(i).Item("POID")) <> Trim(strPOID) Then
                            If Not IsDBNull(dtTnADtl.Rows(i).Item("BuyerPODt")) Then
                                Response.Write("" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("BuyerPODt")) & "")
                            Else
                                Response.Write("" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ReciptDate")) & "")
                            End If
                        End If
                        Response.Write("</a>&nbsp;</td>")

                        ' Season
                        If blnShowSeason Then
                            Response.Write("<td width='22%' align='left' valign='top' class='BorderRight " & IIf(Trim(dtTnADtl.Rows(i).Item("POID")) = Trim(strPOID), "", "BorderTop") & " questext2' " & strPOToolTip & ">")
                            If Trim(dtTnADtl.Rows(i).Item("POID")) <> Trim(strPOID) Then
                                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POID") & Chr(34) & ")' class='questions'>")
                                Response.Write(Trim(dtTnADtl.Rows(i).Item("SeasonDescr")) & "</a>")
                            End If
                            Response.Write("&nbsp;</td>")
                        End If

                    End If

                    ' PO Item Tooltip
                    strItemRef = "" : strItemBody = ""
                    If Trim(dtTnADtl.Rows(i).Item("CustomerItemRef")) <> "" Then
                        strItemRef = Trim(dtTnADtl.Rows(i).Item("CustomerItemRef"))
                        If Trim(dtTnADtl.Rows(i).Item("SetColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtTnADtl.Rows(i).Item("SetColorDescr")) & ")"
                    ElseIf Trim(dtTnADtl.Rows(i).Item("VendorItemRef")) <> "" Then
                        strItemRef = Trim(dtTnADtl.Rows(i).Item("VendorItemRef"))
                        If Trim(dtTnADtl.Rows(i).Item("SetColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtTnADtl.Rows(i).Item("SetColorDescr")) & ")"
                    ElseIf Trim(dtTnADtl.Rows(i).Item("SetItemNo")) <> "" Then
                        strItemRef = FrontObject.removeZeros(dtTnADtl.Rows(i).Item("SetItemNo"), 2)
                        If Trim(dtTnADtl.Rows(i).Item("SetColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtTnADtl.Rows(i).Item("SetColorDescr")) & ")"
                    Else
                        strItemRef = Trim(dtTnADtl.Rows(i).Item("ItemSet"))
                    End If

                    If Trim(dtTnADtl.Rows(i).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>Vendor Ref:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("VendorItemRef")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("CustomerItemRef2")) <> "" Then strItemBody &= "<b>Article No.:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("CustomerItemRef2")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("UPCNo")) <> "" Then strItemBody &= "<b>UPC:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("UPCNo")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Description:</b> " & Replace(Replace(Replace(dtTnADtl.Rows(i).Item("CustomerItemDescr"), "'", "&#039;"), Chr(10), ""), Chr(13), "<br />") & "<br />"

                    strToolTip = ""
                    If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                        strToolTip = "title='header=[" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                            & "<sup class=ErrorMessage>" & IIf(dtTnADtl.Rows(i).Item("POItemStatus") = "65", "Closed", IIf(dtTnADtl.Rows(i).Item("POItemStatus") = "50", "Cancel", IIf(dtTnADtl.Rows(i).Item("POItemStatus") = "20", "On Hold", ""))) & "</sup>" _
                            & "] " _
                            & "body=[<span>" & strItemBody & "</span>]'"
                    End If

                    ' Hot Status
                    Response.Write("<td width='1%' align='left' valign='top' class='BorderTop questext2' " & strToolTip & ">")
                    Response.Write("<img style='CURSOR: pointer' alt='Set Item Visibility' " _
                        & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtTnADtl.Rows(i).Item("HotStatus"))) & "' " _
                        & " " & IIf(intMode > 0, "onclick='TogglePOItemVisibility(this," & Chr(34) & Trim(dtTnADtl.Rows(i).Item("POItemHdrID")) & Chr(34) & ", " & Val(CommonFxn.GetValidationValue(10)) & ")' ", "") & " " _
                        & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")
                    Response.Write("</td>")

                    ' PO Item Status
                    Response.Write("<td width='1%' align='left' valign='top' class='BorderTop questext2' " & strToolTip & ">")
                    If dtTnADtl.Rows(i).Item("POItemStatus") > 0 Then
                        strValue = FrontObject.PurchaseOrderStatus(Val(dtTnADtl.Rows(i).Item("POItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                        strValue2 = FrontObject.PurchaseOrderStatus(Val(dtTnADtl.Rows(i).Item("POItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                        Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")

                    Else
                        Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Customer item Ref
                    Response.Write("<td width='22%' align='left' valign='top' class='BorderRight BorderTop questext2'" & strToolTip & ">")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POID") & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POItemHdrID") & Chr(34) & ")' class='questions'>")
                    Response.Write("" & strItemRef & "")
                    Response.Write("</a>&nbsp;</td>")

                    ' Item No
                    Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTop questext2'" & strToolTip & ">")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POID") & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POItemHdrID") & Chr(34) & ")' class='questions'>")
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        Response.Write("" & Trim(dtTnADtl.Rows(i).Item("ItemNo")) & "")
                    Else
                        Response.Write("" & FrontObject.removeZeros(dtTnADtl.Rows(i).Item("ItemNo"), 2) & "")
                    End If
                    If Trim(dtTnADtl.Rows(i).Item("ItemColorDescr")) <> "" Then Response.Write(" (" & Trim(dtTnADtl.Rows(i).Item("ItemColorDescr")) & ")")
                    Response.Write("</a>&nbsp;</td>")

                    ' Item Description
                    Response.Write("<td width='40%' align='left' valign='top' class='BorderRight BorderTop questext2'" & strToolTip & ">")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POID") & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POItemHdrID") & Chr(34) & ")' class='questions'>")
                    If Trim(dtTnADtl.Rows(i).Item("CustomerItemDescr")) <> "" Then
                        Response.Write("" & Trim(dtTnADtl.Rows(i).Item("CustomerItemDescr")) & "")
                    Else
                        Response.Write("" & Trim(dtTnADtl.Rows(i).Item("ItemDescr")) & "")
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    ' Order Qty
                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRight BorderTop questext2'" & strToolTip & ">")
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POID") & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POItemHdrID") & Chr(34) & ")' class='questions'>")
                    Response.Write("" & Format(Val(dtTnADtl.Rows(i).Item("OrderQty")), "##,##0") & "</a>&nbsp;</td>")

                    strItemBody = ""
                    If Not IsDBNull(dtTnADtl.Rows(i).Item("ExtendedDt")) Then
                        strItemBody &= "<span class=ErrorMessage>" _
                        & "<b>" & FrontObject.ConvertInt2String(dtTnADtl.Rows(i).Item("NoOfExtension")) & " Extention:</b> " _
                        & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ExtendedDt")) _
                        & "</span><br />"
                    End If
                    If Not IsDBNull(dtTnADtl.Rows(i).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ETD")) & "<br />"
                    If Not IsDBNull(dtTnADtl.Rows(i).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ShipTargetDt")) & "<br />"
                    If blnShowCommercialInfo And Not IsDBNull(dtTnADtl.Rows(i).Item("ConfirmDelDt")) Then
                        strItemBody &= "<span " & IIf(IsDBNull(dtTnADtl.Rows(i).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ConfirmDelDt")) & "</span><br />"
                    End If
                    If Not IsDBNull(dtTnADtl.Rows(i).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ExFactory")) & "<br />"
                    If blnShowCommercialInfo And Not IsDBNull(dtTnADtl.Rows(i).Item("DeliveryDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("DeliveryDt")) & "<br />"
                    If blnShowCommercialInfo And Not IsDBNull(dtTnADtl.Rows(i).Item("InDCDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("InDCDate")) & "<br />"
                    If blnShowCommercialInfo And Not IsDBNull(dtTnADtl.Rows(i).Item("InStoreDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("InStoreDate")) & "<br />"
                    If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("ShipVia")) <> "" Then strItemBody &= "<b>Ship Via:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("ShipVia")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("ShipmentTerm")) <> "" Then strItemBody &= "<b>Ship Term:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("ShipmentTerm")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("PortofLoading")) <> "" Then strItemBody &= "<b>Port of Loading:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("PortofLoading")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("PortofDischarge")) <> "" Then strItemBody &= "<b>Port of Discharge:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("PortofDischarge")), "'", "&#039;") & "<br />"
                    If Trim(dtTnADtl.Rows(i).Item("Destination")) <> "" Then strItemBody &= "<b>Final Desitinition:</b> " & Replace(Trim(dtTnADtl.Rows(i).Item("Destination")), "'", "&#039;") & "<br />"

                    strToolTip = ""
                    If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                        strToolTip = "title='header=[" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                            & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtTnADtl.Rows(i).Item("POItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</sup>" _
                            & "] " _
                            & "body=[<span>" & strItemBody & "</span>]'"
                    End If

                    ' Item Brief Descr
                    If blnShowItemBriefDescr Then
                        Response.Write("<td width='2%' align='left' nowrap valign='top' class='BorderRight BorderTop questext2' " & strToolTip & ">")
                        Response.Write(Trim(dtTnADtl.Rows(i).Item("setItemBriefDescr")))
                        Response.Write("&nbsp;</td>")
                    End If

                    ' Theme
                    If blnShowTheme Then
                        Response.Write("<td width='2%' align='left' nowrap valign='top' class='BorderRight BorderTop questext2' " & strToolTip & ">")
                        Response.Write(Trim(dtTnADtl.Rows(i).Item("SetThemeDescr")))
                        Response.Write("&nbsp;</td>")
                    End If

                    ' No. of Extension
                    Response.Write("<td width='2%' align='left' nowrap valign='top' class='BorderTop questext2' " & strToolTip & ">")
                    If Not IsDBNull(dtTnADtl.Rows(i).Item("ExtendedDt")) And dtTnADtl.Rows(i).Item("NoOfExtension") > 0 Then
                        Response.Write("<a href='javascript:CallForm(" & Chr(34) & "EXDLY" & Chr(34) & "," & Chr(34) & dtTnADtl.Rows(i).Item("POItemHdrID") & Chr(34) & "," & Chr(34) & Chr(34) & ")' class='questions'>")
                        Response.Write("" & FrontObject.ConvertInt2String(dtTnADtl.Rows(i).Item("NoOfExtension")) & "")
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    ' Latest Delivery Date
                    Response.Write("<td width='2%' align='left' nowrap valign='top' class='BorderRight BorderTop questext2' " & strToolTip & ">")
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("LatestDelDt")) & "")
                    Response.Write("&nbsp;</td>")

                    ' End Date
                    Response.Write("<td width='2%' align='center' nowrap valign='top' class='BorderRight BorderTop questext2' " & strToolTip & ">")
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("TnAEndDt")) & "")
                    Response.Write("&nbsp;</td>")

                    ' Select
                    Response.Write("<td width='2%' align='center' nowrap valign='top' class='BorderRight BorderTop'>")
                    Response.Write("<input type='checkbox' id='chkUpdate' name='chkUpdate' value='" & Trim(dtTnADtl.Rows(i).Item("POTnAID")) & "|" & Trim(dtTnADtl.Rows(i).Item("POItemDtlID")) & "' " & IIf(blnCanTarget Or blnCanActual, "", " disabled ") & " onclick='javascript:OnChkUpdate(" & i & ")' />")

                    Response.Write("<input type='hidden' name='hdCanDo' id='hdCanDo' value='" & IIf(blnCanTarget, 1, 0) & "|" & IIf(blnCanActual, 1, 0) & "|" & IIf(blnCanRemove, 1, 0) & "' />")
                    Response.Write("<input type='hidden' name='hdTeamMode' id='hdTeamMode' value='" & Val(dtTnADtl.Rows(i).Item("TeamMode")) & "' />")
                    Response.Write("<input type='hidden' name='hdEndDt' id='hdEndDt' value='" & IIf(dtMaxTargetDt.Year - Now.Year > 50, "", CommonFxn.DateCheck.DateToString(dtMaxTargetDt)) & "' />")
                    Response.Write("<input type='hidden' name='hdPOTnAID' id='hdPOTnAID' value='" & Trim(dtTnADtl.Rows(i).Item("POTnAID")) & "' />")
                    Response.Write("<input type='hidden' name='hdPOTnAActivityDays_" & i & "' id='hdPOTnAActivityDays_" & i & "' value='" & Val(dtTnADtl.Rows(i).Item("ActivityDays")) & "' />")
                    Response.Write("</td>")

                    ' Start Estimate Date
                    If InStr("__2__3__", "_" & intActivityType & "_") > 0 Then
                        Response.Write("<td width='4%' align='center' nowrap valign='top' class='BorderRight BorderTop questext2'>")
                        Response.Write("<input type='hidden' name='hdStartEstimated2' id='hdStartEstimated2' value='" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartEstimatedDt")) & "' />")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtStartEstimated_" & i, "hdStartEstimated", CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartEstimatedDt")), , blnCanTarget, True, i, , "checkFedDate(" & i & ", " & Chr(34) & "StartEstimated" & Chr(34) & ", " & Chr(34) & "hdEndDt" & Chr(34) & ", 1)"))
                        Response.Write("</td>")
                    End If

                    ' Estimate Date
                    Response.Write("<td width='4%' align='center' nowrap valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type='hidden' name='hdEstimated2' id='hdEstimated2' value='" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("EstimatedDt")) & "' />")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtEstimated_" & i, "hdEstimated", CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("EstimatedDt")), , blnCanTarget, True, i, , "checkFedDate(" & i & ", " & Chr(34) & "Estimated" & Chr(34) & ", " & Chr(34) & "hdEndDt" & Chr(34) & ", 0)"))
                    Response.Write("</td>")

                    '' Target Revision As Rejected
                    If blnTarget AndAlso blnReasonRejection Then
                        Response.Write("<td width='1%' align='center' nowrap valign='top' class='BorderRight BorderTop questext2'>")
                        Response.Write("<input type=checkbox id='txtRevisionAsRejected_" & i & "' name='txtRevisionAsRejected_" & i & "' value='" & Trim(dtTnADtl.Rows(i).Item("POTnAID")) & "|" & Trim(dtTnADtl.Rows(i).Item("POItemDtlID")) & "' " & IIf(blnCanTarget, "", " disabled ") & " style='visibility:hidden' />")
                        Response.Write("<input type=hidden name='hdRevisionAsRejected' id='hdRevisionAsRejected' value='' />")
                        Response.Write("</td>")
                    End If

                    '' Target Revision Reason
                    If blnTarget Then
                        Response.Write("<td width='4%' align='center' nowrap valign='top' class='BorderRight BorderTop questext2'>")
                        Response.Write("<input type=text name='txtRevisionReason_" & i & "' id='txtRevisionReason_" & i & "' value='' " & IIf(blnCanTarget, "", " disabled readonly ") & " class='InputBorder questext2' style='width: 100px; visibility:hidden' maxlength=2000 />")
                        Response.Write("<input type=hidden name='hdRevisionReason' id='hdRevisionReason' value='" & Replace(dtTnADtl.Rows(i).Item("Remarks"), "'", "&#39;") & "' />")
                        Response.Write("</td>")
                    End If

                    ' Plan Date
                    Response.Write("<td width='4%' align='center' nowrap valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type='hidden' name='hdPlanDt2' id='hdPlanDt2' value='" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("PlanDt")) & "' />")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtPlanDt_" & i, "hdPlanDt", CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("PlanDt")), , blnCanTarget, True, i, , "checkFedDate(" & i & ", " & Chr(34) & "PlanDt" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", 16)"))
                    Response.Write("</td>")

                    ' Start Actual Date
                    If InStr("__2__3__", "_" & intActivityType & "_") > 0 Then
                        bVal = blnCanActual AndAlso Trim(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ActualDt"))) = ""
                        Response.Write("<td width='4%' align='center' nowrap valign='top' class='BorderRight BorderTop questext2'>")
                        Response.Write("<input type='hidden' name='hdStartActual2' id='hdStartActual2' value='" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartActualDt")) & "' />")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtStartActual_" & i, "hdStartActual", CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartActualDt")), , bVal, False, i, , "checkFedDate(" & i & ", " & Chr(34) & "StartActual" & Chr(34) & ", " & Chr(34) & "hdActual" & Chr(34) & ", 11)"))
                        Response.Write("</td>")

                        If blnCanResubmit Then
                            bVal = blnCanActual AndAlso Trim(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartActualDt"))) <> "" AndAlso Trim(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ActualDt"))) = ""
                            Response.Write("<td width='1%' align='center' nowrap valign='top' class='BorderRight BorderTop questext2'>")
                            Response.Write("<input type=checkbox id='txtResubmitStartActualDt_" & i & "' name='txtResubmitStartActualDt_" & i & "' value='" & Trim(dtTnADtl.Rows(i).Item("POTnAID")) & "|" & Trim(dtTnADtl.Rows(i).Item("POItemDtlID")) & "' " & IIf(bVal, "", " disabled ") & " style='visibility:hidden' />")
                            Response.Write("<input type=hidden name='hdResubmitStartActualDt' id='hdResubmitStartActualDt' value='' />")
                            Response.Write("</td>")
                        End If
                    End If

                    ' Actual Date
                    Response.Write("<td width='4%' align='center' nowrap valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type='hidden' name='hdActual2' id='hdActual2' value='" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ActualDt")) & "' />")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtActual_" & i, "hdActual", CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ActualDt")), , blnCanActual, , i, , "checkFedDate(" & i & ", " & Chr(34) & "Actual" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", 10)"))
                    Response.Write("</td>")

                    ' Responsibility
                    Response.Write("<td width='12%' align='left' valign='top' class='BorderRight BorderTop questext2' " & strPOToolTip & ">")
                    Response.Write("" & Trim(dtTnADtl.Rows(i).Item("Responsibility")) & "")
                    Response.Write("&nbsp;</td>")

                    ' Inspector
                    If blnShowSubTeamMember Then
                        Response.Write("<td nowrap width='1%' align='left' nowrap valign='top' class='BorderRight BorderTop questext2'>")
                        Response.Write("<input type='hidden' name='hdSubTeamMemberID_" & i & "' id='hdSubTeamMemberID_" & i & "' value='' />")
                        If blnCanTarget Then
                            Response.Write("<input type='text' name='txtSubTeamMemberDs_" & i & "' id = 'txtSubTeamMemberDs_" & i & "' " & _
                                 " value='" & Replace(Trim(dtTnADtl.Rows(i).Item("SubTeamMemberName")), "'", "&#39;") & "' " & _
                                 " readonly disabled class='InputNoBorder questext2' style='width:80px; height: 16px; background-color: transparent' />")
                            strValue = "jsOpenHelp(" & Chr(34) & "349" & Chr(34) & ", " & Chr(34) & "txtSubTeamMemberDs_" & i & "" & Chr(34) & ", " _
                                    & " " & Chr(34) & "hdSubTeamMemberID_" & i & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " _
                                    & " " & Chr(34) & "d.SubTeamHdrID = '" & Trim(dtTnADtl.Rows(i).Item("QRTeamID")) & "' And um.recEnable > 0 " & Chr(34) & ")"
                            Response.Write("<img style='cursor: pointer; visibility:hidden' alt='Select Inspector' name='imgSubTeamMemberID_" & i & "' id='imgSubTeamMemberID_" & i & "' " & _
                                " onclick='" & Replace(strValue, "'", ")Q(") & "' " & _
                                " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
                        Else : Response.Write("" & Trim(dtTnADtl.Rows(i).Item("SubTeamMemberName")) & "")
                        End If
                        Response.Write("</td>")
                    End If

                    ' Qty Produced
                    If intActivityType = 3 Then
                        Response.Write("<td width='1%' align='center' nowrap valign='top' class='BorderRight BorderTop questext2'>")
                        Response.Write("<img style='CURSOR: pointer' onclick='javascript:ProductionLog(" & Chr(34) & dtTnADtl.Rows(i).Item("POTnAID") & Chr(34) & ")' alt='" & IIf(dtTnADtl.Rows(i).Item("ProdQty") > 0, "Produced-T-D: " & Format(dtTnADtl.Rows(i).Item("ProdQty"), "##,##0.##"), "Open Production Feedback") & "' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' name='imgProdLogHelp' />")
                        Response.Write("</td>")
                    End If

                    ' Remarks
                    Response.Write("<td width='10%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type=text name='txtActivityRemarks_" & i & "' id='txtActivityRemarks_" & i & "' disabled value='" & Replace(dtTnADtl.Rows(i).Item("Remarks"), "'", "&#39;") & "' " & IIf(blnCanTarget Or (blnCanActual OrElse blnNotApplicable), "", " readonly ") & " class='InputBorder questext2' style='width: 100px' maxlength=2000 />")
                    Response.Write("<input type=hidden name='hdActivityRemarks' id='hdActivityRemarks' value='" & Replace(dtTnADtl.Rows(i).Item("Remarks"), "'", "&#39;") & "' />")
                    Response.Write("</td>")

                    ' Remove
                    Response.Write("<td width='2%' align='center' nowrap valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type=checkbox id=chkRem name=chkRem " & IIf(blnCanRemove, "", " disabled ") & " value='" & Trim(dtTnADtl.Rows(i).Item("POTnAID")) & "|" & FrontObject.removeZeros(dtTnADtl.Rows(i).Item("ItemNo"), 2) & "' />")
                    Response.Write("</td>")

                    ' Not Applicable
                    Response.Write("<td width='2%' align='center' nowrap valign='top' class='BorderRightSilver BorderTop questext2'>")
                    Response.Write("<input type=checkbox id=chkNA name=chkNA " & IIf(blnNotApplicable, "", " disabled ") & " value='" & Trim(dtTnADtl.Rows(i).Item("POTnAID")) & "|" & FrontObject.removeZeros(dtTnADtl.Rows(i).Item("ItemNo"), 2) & "' />")
                    Response.Write("</td>")

                    Response.Write("</tr>")
                End If

                strPOID = Trim(dtTnADtl.Rows(i).Item("POID"))
            Next
            ' -----------------------------------------------------------------------------

            ' -- Display Footer -----------------------------------------------------------
            Response.Write("<tr class='lightsilver'>")
            ' Description Columns
            Response.Write("<td nowrap colspan=" & iColumnDescription & " align='right' valign='middle' class='BorderLeftSilver BorderTop BorderBottomSilver BorderRight questext2'>&nbsp;")
            If intMode > 0 And (blnTarget Or blnActual) And intUpdateCount > 0 Then
                Response.Write("<input type='button' id='btnUploadJS' name='btnUploadJS' value='Upload File...' onclick='UploadFile()' class='InputButtonBorder XXSmall' style='height:22px; width: 100px' />")
            End If
            Response.Write("&nbsp;</td>")

            ' Content Columns
            Response.Write("<td nowrap colspan=" & iColumnContent & " align='left' valign='middle' class='BorderTop BorderBottomSilver BorderRight questext2'>&nbsp;")
            If intMode > 0 And (blnTarget Or blnActual) And intUpdateCount > 0 Then
                Response.Write("<input type='button' id='btnUpdateJS' name='btnUpdateJS' value='Update Data' onclick='SaveActivity()' class='InputButtonBorder XXSmall' style='height:22px; width: 100px' />")
            End If
            Response.Write("&nbsp;</td>")

            ' Remove Columns
            Response.Write("<td nowrap colspan=1 align='left' valign='center' class='BorderTop BorderBottomSilver BorderRight questext2'>&nbsp;")
            If intMode > 0 And (blnTarget Or blnActual) And intUpdateCount > 0 And CommonFxn.User.ContactType < 1 Then
                Response.Write("<input type='button' id='btnDeleteJS' name='btnDeleteJS' value='Delete...' onclick='DeleteActivites()' class='InputButtonBorder XXSmall' style='height:22px; width: 60px' />&nbsp;&nbsp;")
                'Response.Write("<input type='button' id='btnNotApplicableJS' name='btnNotApplicableJS' value='Not Applicable' onclick='NotApplicableActivites()' class='InputButtonBorder XXSmall' style='height:22px; width: 90px' />")
            End If
            Response.Write("&nbsp;</td>")

            ' Not Applicable Columns
            Response.Write("<td nowrap colspan=1 align='left' valign='center' class='BorderTop BorderBottomSilver BorderRightSilver questext2'>&nbsp;")
            If intMode > 0 And (blnTarget Or blnActual) And intUpdateCount > 0 And CommonFxn.User.ContactType < 1 Then
                'Response.Write("<input type='button' id='btnDeleteJS' name='btnDeleteJS' value='Delete...' onclick='DeleteActivites()' class='InputButtonBorder XXSmall' style='height:22px; width: 60px' />&nbsp;&nbsp;")
                Response.Write("<input type='button' id='btnNotApplicableJS' name='btnNotApplicableJS' value='Not Applicable' onclick='NotApplicableActivites()' class='InputButtonBorder XXSmall' style='height:22px; width: 90px' />")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------
            Response.Write("</table>")

        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, arrTemp(), arrVal(), strTRNewRowID As String
            Dim i, intError As Integer
            Dim bResubmit As Boolean

            'Updating the DataTable
            strQry = Trim(Request("hdSave"))
            If Trim(strQry) = "" Then Exit Sub
            arrTemp = Split(strQry, "|~!")
            If IsNothing(arrTemp) Then Exit Sub

            intError = 0
            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "|")
                If arrVal.Length < 17 Then ReDim Preserve arrVal(16)
                If Trim(arrVal(0)) = "" OrElse Val(arrVal(2)) <> 1 Then Continue For

                bResubmit = Val(arrVal(16)) > 0 And Trim(arrVal(6)) <> "" And Trim(arrVal(5)) = ""

                strQry = " Update POTnA set " & _
                    " EstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrVal(3))) & ", " & _
                    " StartEstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(IIf(Trim(arrVal(4)) <> "", Trim(arrVal(4)), Trim(arrVal(3)))) & ", " & _
                    " ActualDt = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrVal(5))) & ", " & _
                    " StartActualDt = " & IIf(bResubmit, "null", CommonFxn.DateCheck.GetStr2DateToSave(IIf(Trim(arrVal(6)) <> "", Trim(arrVal(6)), Trim(arrVal(5))))) & ", " & _
                    " PlanDt = " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrVal(7))) & ", " & _
                    " SubTeamMemberID = " & IIf(Trim(arrVal(10)) = "", "null", "'" & Trim(arrVal(10)) & "'") & ", " & _
                    " Remarks = '" & Replace(Trim(arrVal(8)), "'", "''") & "', " & _
                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & Trim(arrVal(0)) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then intError += 1

                If Val(arrVal(11)) = 1 And Trim(arrVal(14)) <> "" And Trim(arrVal(13)) <> "" Then      '' Update Target Revision Log
                    strTRNewRowID = CommonFxn.GenerateNewID("POTnATargetRevision")
                    strQry = " INSERT INTO POTnATargetRevision (pRowID, LocID, POTnAID, " & _
                        "       StartEstimatedDt, EstimatedDt, StartActualDt, recStatus, ExtnRemarks, recEnable, recDirty, recUser) " & _
                        " Values( '" & strTRNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(arrVal(0)) & "', " & _
                            " " & IIf(Trim(arrVal(15)) <> Trim(arrVal(4)), CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrVal(15))), "NULL") & ", " & _
                            " " & IIf(Trim(arrVal(14)) <> Trim(arrVal(3)), CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrVal(14))), "NULL") & ", " & _
                            " NULL, '" & Val(arrVal(12)) & "', '" & Replace(Trim(arrVal(13)), "'", "''") & "', " & _
                            " 1, 1, '" & CommonFxn.User.ID & "') "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then intError += 1
                End If

                '' Resubmit
                If bResubmit Then      '' Update Target Revision Log
                    strTRNewRowID = CommonFxn.GenerateNewID("POTnATargetRevision")
                    strQry = " INSERT INTO POTnATargetRevision (pRowID, LocID, POTnAID, " & _
                        "       StartEstimatedDt, EstimatedDt, StartActualDt, recStatus, ExtnRemarks, recEnable, recDirty, recUser) " & _
                        " Values( '" & strTRNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(arrVal(0)) & "', NULL, NULL, " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrVal(6))) & ", " & _
                            "  1, '', 1, 1, '" & CommonFxn.User.ID & "') "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then intError += 1
                End If
                If Not POFxn.UpdatePOItemProductionQty(Trim(arrVal(1))) Then intError += 1

                'strQry = " Update POItemDtl set EndDt = (Select Max(POTnA.EstimatedDt) " & _
                '    "                                       From POTnA Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
                '    " Where pRowID = '" & Trim(arrval(1)) & "' "
                'If CommonFxn.ExecuteQuery(strQry) < 0 Then intError += 1

            Next

            If intError > 0 Then
                ErrorCode2Msg("Could not update the activity for some of the Items")
                LoadData()
                Exit Sub
            End If
            If Not LoadData() Then intCloseMe = 1
            If intCloseMe < 1 Then btnLoadTnA_ServerClick(btnLoadTnA, New EventArgs())
            intRefreshParent = 1
        End Sub

        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strTemp, arrCheck(), arrRow(), strQry As String
            Dim i As Integer
            Dim intError, iError As Integer

            strTemp = Request("chkRem")
            If Trim(strTemp) = "" Then Exit Sub

            intError = 0 : arrRow = Split(strTemp, ",")
            For i = 0 To arrRow.Length - 1
                arrCheck = arrRow(i).Split("|")

                ' Delete PO TnA Alert Remarks
                strQry = " Delete TnAPendingTempRemarks Where TnAPendingTempID in (Select pRowID from TnAAlertTempDtl where TnAID= '" & Trim(arrCheck(0)) & "')"
                iError = CommonFxn.ExecuteQuery(strQry)

                If iError >= 0 Then
                    strQry = " Delete TnAAlertTempDtl Where TnaID = '" & Trim(arrCheck(0)) & "'"
                    iError = CommonFxn.ExecuteQuery(strQry)

                    If iError >= 0 Then
                        strQry = " Delete POTnATargetRevision Where POTnAID = '" & Trim(arrCheck(0)) & "'"
                        iError = CommonFxn.ExecuteQuery(strQry)

                        If iError >= 0 Then
                            strQry = " Delete POTnA Where pRowID = '" & Trim(arrCheck(0)) & "'"
                            iError = CommonFxn.ExecuteQuery(strQry)
                        End If
                    End If
                End If
                intError += IIf(iError < 0, 1, 0)
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") & IIf(iError < 0, "0", "1") & "`" & arrCheck(1)
            Next
            If intError > 0 Then
                ErrorCode2Msg("Could not delete the activity for some of the Items")
            End If
            If Not LoadData() Then intCloseMe = 1
            intRefreshParent = 1
        End Sub
        Protected Sub btnNotApplicable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnNotApplicable.ServerClick
            Dim strTemp, arrCheck(), arrRow(), strQry, strRemarks As String
            Dim i As Integer
            Dim intError, iError As Integer

            strTemp = Request("chkNA")
            strRemarks = Request("hdARemarks2")
            If Trim(strTemp) = "" Then Exit Sub

            intError = 0 : arrRow = Split(strTemp, ",")
            For i = 0 To arrRow.Length - 1
                arrCheck = arrRow(i).Split("|")

                ' Not Applicable PO TnA Activity
                strQry = " Update POTnA set recEnable=0,Remarks='" & strRemarks & "' Where pRowID = '" & Trim(arrCheck(0)) & "'"
                iError = CommonFxn.ExecuteQuery(strQry)
            Next
            If intError > 0 Then
                ErrorCode2Msg("Could not update the activity for some of the Items")
            End If
            If Not LoadData() Then intCloseMe = 1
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
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POTnAWizard,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('POTNAWIZARD', POTnAWizard, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- Set Activity List -----------------------------------------------
            sbScript.Append(" var sActivityStatusComboString = '~!|Pending~2|Completed~7' " & vbNewLine)
            sbScript.Append("      +'~!|Not Submitted~1|Submitted, Not Approve~5|Approved~7' " & vbNewLine)
            sbScript.Append("      +'~!|Not Started~1|Started, Not Complete~5|Completed~7'; " & vbNewLine)

            sbScript.Append("   function jsChangeActivity(){ " & vbNewLine)
            sbScript.Append("   var iActType, sRtnVal, arrVal, sCombo; " & vbNewLine)
            sbScript.Append("   SetComboBoxByID('cboActivity','hdPOTnARowID',''); " & vbNewLine)
            sbScript.Append("   if(sActivityStatusComboString==null || sActivityStatusComboString==undefined || IsBlank(sActivityStatusComboString)) return;" & vbNewLine)
            sbScript.Append("   arrVal=sActivityStatusComboString.split('~!|'); " & vbNewLine)
            sbScript.Append("   if(arrVal.length < 4) return;" & vbNewLine)

            sbScript.Append("   sRtnVal = POTnAWizard.LoadActivityType(GetValueByID('hdPOTnARowID')); " & vbNewLine)
            sbScript.Append("   if(sRtnVal==null||sRtnVal==undefined||getInteger(sRtnVal.value) < 0) return; " & vbNewLine)
            sbScript.Append("   iActType = getInteger(sRtnVal.value); " & vbNewLine)
            sbScript.Append("   if(!IsBlank(GetValueByID('hdActivityType')) && (getInteger(GetValueByID('hdActivityType')) == iActType)) return; " & vbNewLine)
            sbScript.Append("   SetValueByID('hdActivityType', '', iActType);" & vbNewLine)

            sbScript.Append("   if(iActType==2 ||iActType==3){ " & vbNewLine)
            sbScript.Append("       sCombo = arrVal[iActType]; " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else{ " & vbNewLine)
            sbScript.Append("       sCombo = arrVal[1];" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   FillComboStringByID('cboActivityStatus', sCombo, 'hdActivityStatus', 'All');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            If Not IsNothing(ViewState("ActivityList")) Then
                sbScript.Append(ViewState("ActivityList").ToString() & vbNewLine)
                sbScript.Append("FillCombo(GetValueObj('cboActivity'), ActivityArray, GetValueObj('hdPOTnARowID'));" & vbNewLine)
                sbScript.Append("FillComboFromArray('cboActivityDone', ActivityArray, 'hdActivityDone', '--No Filter--', '');" & vbNewLine)

                sbScript.Append("   jsChangeActivity(); " & vbNewLine)
            End If
            '' ----------------------------------------------------------------------

            '' ----------------------------------------------------------------------

            '' ---- Set Checkbox ----------------------------------------------------
            sbScript.Append("OnChkUpdateAll();" & vbNewLine)
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
