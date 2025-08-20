Namespace BuyerEaseBH

    Partial Class BuyerPoHelp
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public POFxn As POClass
        Public dtSourcePO, ItemTable As DataTable

        Public strOptionID, strPOSetRowID, strCustomerID, strVendorID, strPOTypeID, strPOTypeDescr, strPOID, strCaptionConfigPrefix As String
        Public intPageSize, intSelectedPage, intTotalPages, intDtFormat As Integer
        Public blnShowCompany, blnShowCustomer, blnShowVendor As Boolean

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
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strCustomerID = Trim(Request("CustomerID"))
            strVendorID = Trim(Request("VendorID"))
            strPOSetRowID = Trim(Request("POSetRowID"))
            strPOID = Trim(Request("POID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            ' ----- Work on Paging -----------------------------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------------------------------

            If Not Page.IsPostBack Then
                FillComboValue()
            End If
            ItemTable = FillBuyerDetails()
            Me.Title = strPOTypeDescr & " Help"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub cboPoType_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboPoType.SelectedIndexChanged, cboStatus.SelectedIndexChanged, Btngo.ServerClick
            intSelectedPage = 0
        End Sub

#Region " Load Data "
        Private Sub FillComboValue()
            FrontObject.Add2DropDown(cboPoType, "Temporary", "1")
            FrontObject.Add2DropDown(cboPoType, "Confirmed", "2")
            'FrontObject.Add2DropDown(cboPoType, "New PO", "3")

            FrontObject.Add2DropDown(cboStatus, "Open", "00")
            FrontObject.Add2DropDown(cboStatus, "On Hold", "20")
            FrontObject.Add2DropDown(cboStatus, "Cancel", "50")
            FrontObject.Add2DropDown(cboStatus, "Close", "65")
        End Sub
        Private Function FillBuyerDetails(Optional ByVal strColRange As String = "") As DataTable
            Dim Dataset As New DataSet()
            Dim strQry As String

            ' -- Load Source PO Details ------------------------------------------------------------
            strQry = " Select POHdr.pRowID, POHdr.POType, POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.IIPoNo, POHdr.ReciptDate, POHdr.BuyerPODt, POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                " POHdr.VendorID, vend.DisplayName As VendorName, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') as CompanyName, " & _
                " POHdr.Status, POHdr.OrderType, POItemHdr.Status As POItemStatus, " & _
                " ISNULL(HdrItm.pRowID,'') As ItemID, ISNULL(HdrItm.ItemNo,'') As ItemNo, ISNULL(HdrItm.ItemDescr,'') As ItemDescr, " & _
                " POItemHdr.ItemSet, POItemHdr.CustomerItemRef, POItemHdr.CustomerItemDescr, POItemHdr.VendorItemRef, " & _
                " ISNULL(POItemHdr.ColorID,'') As ColorID, ISNULL(gdHdrColor.MainDescr,'') As ColorDescr, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ShipTargetDt, POItemHdr.ETD, POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                " ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)) AS LatestDeliveryDate, " & _
                " " & _
                " ISNULL(POHdr.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(umMR.UserName,'') as MR, " & _
                " ISNULL(POHdr.QRID,'') As QRID, ISNULL(umQR.UserName,'') as QR, " & _
                " ISNULL(POHdr.LRID,'') As LRID, ISNULL(umLR.UserName,'') as LR, " & _
                " ISNULL(POHdr.QPAID,'') As QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
                " ISNULL(POHdr.CurrencyID,'') As CurrencyID, ISNULL(GenC.Abbrv,'') as CurrencyDescr, " & _
                " ISNULL(POHdr.PriceTermID,'') As PriceTermID, ISNULL(GenP.Abbrv,'') as PriceTermDescr, " & _
                " " & _
                " ISNULL(POItemHdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID, " & _
                " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate " & _
                " " & _
                " From POHdr " & _
                " Inner Join POItemHdr On POItemHdr.POID = POHdr.pRowID " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID  " & _
                " Left Join ItemMst HdrItm On HdrItm.pRowID = POItemHdr.ItemID  " & _
                " Left join GenMst gdHdrColor On gdHdrColor.pGenRowID = POItemHdr.ColorID And gdHdrColor.GenID = '010' " & _
                " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = POItemHdr.SOItemDtlID " & _
                " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                " Where POHdr.pRowID = '" & strPOID & "' And POItemHdr.pRowID = '" & strPOSetRowID & "' "
            Dataset = CommonFxn.GetData(strQry)
            dtSourcePO = Dataset.Tables(0)

            If dtSourcePO.Rows.Count < 1 Then Return Nothing
            ' --------------------------------------------------------------------------------------

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtSourcePO.Rows(0).Item("POType")
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            '------------------------------------------------------------------

            ' -- Load Target PO Details -------------------------------------------------------------
            strQry = " Select POHdr.pRowID, POHdr.POType, POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                "  POHdr.IIPoNo, POHdr.ReciptDate, POHdr.BuyerPODt, POHdr.Status, POHdr.OrderType, " & _
                " " & _
                " ISNULL(POHdr.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(umMR.UserName,'') as MR, " & _
                " ISNULL(POHdr.QRID,'') As QRID, ISNULL(umQR.UserName,'') as QR, " & _
                " ISNULL(POHdr.LRID,'') As LRID, ISNULL(umLR.UserName,'') as LR, " & _
                " ISNULL(POHdr.QPAID,'') As QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
                " " & _
                " ISNULL(POHdr.CurrencyID,'') As CurrencyID, ISNULL(GenC.Abbrv,'') as CurrencyDescr, " & _
                " ISNULL(POHdr.PriceTermID,'') As PriceTermID, ISNULL(GenP.Abbrv,'') as PriceTermDescr, " & _
                " ISNULL(POHdr.ShipTo,'') as ShipTo, ISNULL(AssoAddS.DisplayName,'') as ShipToDescr, " & _
                " " & _
                " Max(POItem.DeliveryDt) As DeliveryDate, Max(POItem.ConfirmDelDT) As ConfirmDate, Max(POItem.ShipTargetDt) As ShipTargetDt, " & _
                " Max(ISNULL(POItem.ExtendedDt,ISNULL(POItem.ShipTargetDt,POItem.ConfirmDelDt))) As LatestDelDt, " & _
                " Max(ISNULL(ISNULL(POItem.ETD,POItem.ConfirmDelDt),POItem.ConfirmDelDt)) As ETD, " & _
                " Max(POItem.ExFactory) As ExFactory, " & _
                " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode " & _
                " From POHdr " & _
                " Left Join POItemHdr PoItem On POItem.POID = POHdr.pRowID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID  " & _
                " Left Join AssoAddress AssoAddS On AssoAddS.pRowID = POHdr.ShipTo " & _
                " Where POHdr.pRowID <> '" & strPOID & "' " & _
                "       And Convert(int,POHdr.Status) = " & Val(cboStatus.SelectedItem.Value) & " " & _
                "       And LTRIM(RTRIM(POHdr.BuyerPONo)) " & IIf(Val(cboPoType.SelectedValue) = 2, "<>", "=") & " '' "

            If Val(strPOTypeID) < 20 Then
                strQry &= " And Convert(int, POHdr.POType) < 20 "
            Else
                strQry &= " And Convert(int, POHdr.POType) = " & Val(strPOTypeID) & " "
            End If

            strQry &= " And " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " > 0 "

            If blnShowCustomer Then
                strQry &= " And POHdr.CustomerID = '" & dtSourcePO.Rows(0).Item("CustomerID") & "' "
            Else
                strQry &= " And POHdr.CompanyID = '" & dtSourcePO.Rows(0).Item("CompanyID") & "' "
            End If
            If blnShowVendor Then
                strQry &= " And POHdr.VendorID = '" & dtSourcePO.Rows(0).Item("VendorID") & "' "
            Else
                strQry &= " And POHdr.CompanyID = '" & dtSourcePO.Rows(0).Item("CompanyID") & "' "
            End If
            '"       And ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
            '"           Where (UserTeams.UserType = '05' " & _
            '"                       Or UserTeams.SubTeamID in (Select a.TeamID From POHdr a Where a.pRowID = POHdr.pRowID " & _
            '"                                   UNION Select a.MRTeam From POHdr a Where a.pRowID = POHdr.pRowID " & _
            '"                                   UNION Select ISNULL(a.QRID, '') From POHdr a Where a.pRowID = POHdr.pRowID " & _
            '"                                   UNION Select ISNULL(a.QPAID,'') From POHDr a Where a.pRowID = POHdr.pRowID " & _
            '"                                   UNION Select ISNULL(a.LRID, '') From POHdr a Where a.pRowID = POHdr.pRowID ) ) " & _
            '"           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') in ('00','01') "

            If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2 "
            If strColRange <> "" Then strQry &= " And " & strColRange

            If Trim(TxtSearch.Value) <> "" Then
                strQry &= " And (POHdr.BuyerPoNo like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                      "     Or POHdr.IIPONO like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                      "     Or POHdr.pRowID like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                      "     Or POHdr.pRowID like '" & FrontObject.PadZeros(Replace(Trim(TxtSearch.Value), "'", "''"), 3) & "%' " & _
                      "     Or Team.TeamDescr like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                      "     Or umMR.UserName  like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                      "     Or GenC.MainDescr like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                      "     Or GenP.MainDescr like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                      "     Or AssoAddS.DisplayName like '" & Replace(Trim(TxtSearch.Value), "'", "''") & "%' " & _
                      " ) "
            End If

            strQry &= " Group By POHdr.pRowID, POHdr.POType, POHdr.IIPoNo, POHdr.ReciptDate, " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END), " & _
                " POHdr.BuyerPODt, POHdr.Status, POHdr.OrderType, " & _
                " ISNULL(POHdr.TeamID,''), ISNULL(Team.TeamDescr,''), " & _
                " ISNULL(POHdr.MRTeam,''), ISNULL(umMR.UserName,''), " & _
                " ISNULL(POHdr.QRID,''), ISNULL(umQR.UserName,''), " & _
                " ISNULL(POHdr.LRID,''), ISNULL(umLR.UserName,''), " & _
                " ISNULL(POHdr.QPAID,''), ISNULL(umQPA.UserName,''), " & _
                " ISNULL(GenC.Abbrv,''), ISNULL(GenP.Abbrv,''), ISNULL(AssoAddS.DisplayName,''), " & _
                " ISNULL(POHdr.CurrencyID,''), ISNULL(GenC.Abbrv,''), " & _
                " ISNULL(POHdr.PriceTermID,''), ISNULL(GenP.Abbrv,''), " & _
                " ISNULL(POHdr.ShipTo,''), ISNULL(AssoAddS.DisplayName,''), " & _
                " POHdr.TeamID, POHdr.MRTeam, POHdr.LRID, POHdr.QRID, POHdr.QPAID " & _
                " Order By POHdr.pRowID Desc "

            Dataset = CommonFxn.GetData(strQry)
            FillBuyerDetails = Dataset.Tables(0)
            ' --------------------------------------------------------------------------------------

            ' --- To Compute Total Number of Pages --------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(FillBuyerDetails.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' -----------------------------------------------------------
        End Function
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('BUYERPOHELP', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
