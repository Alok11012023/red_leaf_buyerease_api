Namespace BuyerEaseBH

    Partial Class POAddEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtCompany, dtDtl, dtSize, dtItemDtl, dtTnAMst, dtPOTnA, dtEnclosure, dtItemHdr, _
             dtMR As DataTable
        Public dtCust As DataTable
        Public dr(), drSz(), drSzVal(), Ndr As DataRow
        Public drTemp() As DataRow

        Public strOptionID, strPOTypes, strPOTypesDescr, strpRowID, strRemoveStatus, strQry, strCommunityID As String
        Public strCommDescr, strPOTypeID, strPOTypeDescr, strPOEncl, strAuditLog, strValue, strToolTip As String
        Public intCompanyCount, intDtFormat, intMode, intButton, intCloseMe, intVendorHelp, intSizegroupwithbarcodeanditemID As Integer
        Public blnItemDirty, blnShowCompany, blnShowPOCatg, blnShowCustomer, blnShowVendor, blnVendorPrice, blnPOAdvance As Boolean

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub
        Protected WithEvents btnUpdate As System.Web.UI.HtmlControls.HtmlInputButton


        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(POAddEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strPOTypes = Trim(Request("POTypes"))
            strPOTypeID = Trim(Request("POType"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            strPOTypesDescr = "Adding " & POFxn.GetPOTypeDescr(strPOTypes, strPOTypeID)
            btnSubmit.Value = "Generate " & POFxn.GetPOTypeDescr(strPOTypes, strPOTypeID)

            If CommonFxn.User.ContactType > 0 Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                Exit Sub
            End If
            intCompanyCount = Val(FrontObject.RetrieveInfo("AssoHeader", "AssociateTypeID = '91'", "Count(*)"))
            blnShowCompany = Val(strPOTypeID) > 10 Or intCompanyCount > 1
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            blnVendorPrice = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "061")
            intVendorHelp = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~15")) ''Added By Niraj For Vendor AutoComplete 27 May 2015
            blnPOAdvance = CommonFxn.GetOption("301023000")
            If Not IsPostBack Then
                LoadMRTeam()
                cboMRTeam_SelectedIndexChanged(sender, e)
            End If
            ''PO FILE NUMBER

            'intSizegroupwithbarcodeanditemID = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~91"))
            'txtFileNumber.Visible = False
            'If strOptionID = "302015000" Then

            '    If intSizegroupwithbarcodeanditemID <> 0 Then
            '        txtFileNumber.Visible = True
            '    End If
            'End If
            ''end
            btnSubmit.Attributes.Add("onclick", "return CallSubmitButton()")
            Me.Title = strPOTypesDescr
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Sub LoadMRTeam()
            Dim strQry As String

            'strQry = " Select th.pRowID As MRTeamID, um.UserName As MRTeamDescr " & _
            '  " From SubTeamDtl td " & _
            '  " Inner Join SubTeamHdr th on th.pRowID = td.SubTeamHdrID and th.recEnable = 1 " & _
            '  " Inner Join UserMaster um on um.pUserID = th.HeadUserID " & _
            '  " Where th.UserType = '01' And td.UserID = '" & Trim(CommonFxn.User.ID) & "' and td.recEnable = 1 " & _
            '  " Order by MRTeamDescr "
            strQry = "EXEC Team_LoadSubTeamList @UserID='" & Trim(CommonFxn.User.ID) & "', @UserType='01'"
            DataSet = CommonFxn.GetData(strQry)
            dtMR = DataSet.Tables(0)
            If DataSet.Tables(0).Rows.Count > 0 Then
                FrontObject.FillDropDown(cboMRTeam, DataSet.Tables(0))
            End If
            cboMRTeam.Visible = cboMRTeam.Items.Count > 1
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function CheckCancelledPOAdvance(ByVal CustomerID As String) As String
            Dim dsTemp As DataSet
            Dim str As String = ""
            Dim dblAmt As Double = 0

            CommonFxn = Session("CommonFxn")
            strQry = " Select ISNULL(vAdditionalCharges,0) As vAdditionalCharges, pRowID, ISNULL(BuyerPONo,ISNULL(IIPONo,'')) as BuyerPONo, ISNULL(IIPONo,'') As IIPONo " & _
                " From POHdr Where POHdr.Status = '50' And ISNULL(advPayment_Status,0) = 1 And POHdr.CustomerID = '" & CustomerID & "'"
            dsTemp = CommonFxn.GetData(strQry)

            If dsTemp Is Nothing OrElse dsTemp.Tables(0).Rows.Count < 1 Then Return ""
            For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                dblAmt = dblAmt + Val(dsTemp.Tables(0).Rows(i).Item("vAdditionalCharges"))
                str = str & IIf(Trim(str) <> "", "~", "") & dsTemp.Tables(0).Rows(i).Item("pRowID") & "|" & dsTemp.Tables(0).Rows(i).Item("BuyerPONo")
            Next
            Return dblAmt & "!|!" & str
        End Function
        Private Sub cboMRTeam_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboMRTeam.SelectedIndexChanged
            strQry = ""

            ' -- Check If MR is Selected --------------------------------------------
            If cboMRTeam.Items.Count > 0 Then strQry = Trim(cboMRTeam.SelectedValue)
            If Trim(strQry) = "" Then
                ErrorCode2Msg("User '" & CommonFxn.User.Name & "' is not associated with any M R Team.")
                Exit Sub
            End If
            ' -----------------------------------------------------------------------

            ' -- Load Team ----------------------------------------------------------
            strQry = "Select th.pRowID as TeamID, th.TeamDescr " & _
                " From TeamDtl td " & _
                " Inner Join TeamHdr th on th.pRowID = td.TeamHdrID " & _
                " Where td.UserType = '01' And td.SubTeamID = '" & Trim(cboMRTeam.SelectedValue) & "' " & _
                " Order by TeamDescr "
            ' -----------------------------------------------------------------------
            ' -- Load Customer & Departments ----------------------------------------
            strQry &= "         " & Chr(253) & "        " & _
                " SELECT DISTINCT ah.pRowID as CustomerID, ah.DisplayName as CustomerName, " & _
                " ISNULL(gdDept.MainDescr,'') As DeptDescr, ISNULL(ad.pRowID,'') As DeptID " & _
                " From AssoHeader ah " & _
                " Left Join AssoDepartment ad on ad.AssoMainID = ah.AssociateTypeID And ad.AssoID = ah.pRowID " & _
                " Left Join GenMst gdDept on gdDept.GenID = '315' And gdDept.pGenRowID = ad.DeptID " & _
                " Where ah.AssociateTypeID = '01' and ah.recenable=1 "  'here receNABLE added by Vivek for ACbrother request on 02-Mar-2016

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~07~01")) < 1 Then
                strQry &= " AND EXISTS (SELECT ta.pRowID FROM TeamAssociate ta WHERE ta.AssoMainID = ah.AssociateTypeID " & _
                    " 				And ta.AssoID = ah.pRowID And (ta.DeptID is null Or ISNULL(ta.DeptID,'') = ad.pRowID)  " & _
                    " 				And ta.SubTeamID = '" & Trim(cboMRTeam.SelectedValue) & "' " & _
                    " 			) "
            End If
            strQry &= " Order by CustomerName, CustomerID, DeptDescr, DeptID "
            ' -----------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtCust = DataSet.Tables(1)

            ' --- Fill Team Combo ---------------------------------------------------
            FrontObject.FillDropDown(cboTeam, DataSet.Tables(0))
            cboTeam.Visible = cboTeam.Items.Count > 1
            ' -----------------------------------------------------------------------

            ' --- Fill Company Combo ------------------------------------------------
            If blnShowCompany Then
                FrontObject.FillCompanyAsAssociated(cboCompany, Trim(cboMRTeam.SelectedValue))
                cboCompany.Visible = cboCompany.Items.Count > 1
            End If
            ' -----------------------------------------------------------------------

            ' --- Fill Customer Combo -----------------------------------------------
            Dim intLoop As Integer
            intLoop = 0
            cboCustomer.Items.Clear()
            While intLoop < dtCust.Rows.Count
                strQry = dtCust.Rows(intLoop).Item(1)
                FrontObject.Add2DropDown(cboCustomer, dtCust.Rows(intLoop).Item(1), dtCust.Rows(intLoop).Item(0))
                Do While intLoop < dtCust.Rows.Count
                    If strQry <> dtCust.Rows(intLoop).Item(1) Then Exit Do
                    intLoop += 1
                Loop
            End While
            cboCustomer.Visible = cboCustomer.Items.Count > 1
            ' -----------------------------------------------------------------------
            If cboTeam.Items.Count < 1 Or (blnShowCustomer And cboCustomer.Items.Count < 1) Then
                strQry = "M R Team '" & cboMRTeam.SelectedItem.Text & "' is not associated with any "
                If cboTeam.Items.Count < 1 Then strQry &= "Team"
                If cboTeam.Items.Count < 1 And blnShowCustomer And cboCustomer.Items.Count < 1 Then strQry &= " or "
                If blnShowCustomer And cboCustomer.Items.Count < 1 Then strQry &= " Customer "
                ErrorCode2Msg(strQry)
            Else
                ErrorCode2Msg()
            End If
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim intLoop, iPaddingDays As Integer
            Dim strCustomerID, strVendorID, strCompanyID, strDeptID, strBuyerID, strForwarderID, strVendorBankID, strPurCurrencyID, strCustomersCode, strSeasonID, strDefVal(5), strColorID, strStatus As String
            Dim strQRID, strLRID, strQPAID, strMSDID, strProcTeamID, strProdTeamID, strTestTeamID, strLabelTeamID, strPkgTeamID, strTnC, strBillTo, strShipTo, strCustomerPOFileNumber As String

            strCustomerID = "" : strVendorID = "" : strCompanyID = "" : strDeptID = "" : strBuyerID = "" : strForwarderID = "" : strVendorBankID = ""
            strPurCurrencyID = "" : strCustomersCode = "" : strSeasonID = "" : strTnC = "" : strBillTo = "" : strShipTo = ""
            strQRID = "" : strLRID = "" : strQPAID = ""
            strMSDID = "" : strProcTeamID = "" : strProdTeamID = ""
            strTestTeamID = "" : strLabelTeamID = "" : strPkgTeamID = ""
            ' ============= Get Customer PO File No =======================================================================
            'strCustomerPOFileNumber = ""
            'If strOptionID = "302015000" Then

            '    If intSizegroupwithbarcodeanditemID <> 0 Then
            '        strCustomerPOFileNumber = txtFileNumber.Value
            '    End If
            'End If

            ' ============= Get Data =======================================================================
            If blnShowCompany And cboCompany.Items.Count > 0 Then
                strCompanyID = cboCompany.SelectedValue
            End If

            If blnShowCustomer Then
                If cboCustomer.Items.Count > 0 Then
                    strCustomerID = cboCustomer.SelectedValue
                End If
                strDeptID = Trim(Request("cboDept"))
            Else
                strCustomerID = strCompanyID
            End If
            strVendorID = IIf(blnShowVendor, Trim(Request("hdVendorID")), strCompanyID)
            'strVendorID = hlpVendor.SelectID '' we have replace the existing helpid with the latest user control on 03/08/2011   'IIf(blnShowVendor, Trim(Request("hdVendorID")), strCompanyID)
            strBuyerID = GetBuyer(strCustomerID, strDeptID)
            strBillTo = GetBillTo(strCustomerID)
            strShipTo = GetShipTo(strCustomerID)
            If Val(strPOTypeID) < 50 Then
                strForwarderID = GetAssoAddress("01", strCustomerID, "'39', '42'")
            Else
                strForwarderID = GetAssoAddress("91", strCompanyID, "'39', '42'")
            End If
            If Val(strPOTypeID) > 50 Or (Val(strPOTypeID) < 20 And CommonFxn.GetValidationValue(79) < 1) Then
                strVendorBankID = GetAssoAddress("02", strVendorID, "'35'")
            Else
                strVendorBankID = GetAssoAddress("91", strCompanyID, "'35'")
            End If
            ' ==============================================================================================

            iPaddingDays = Val(FrontObject.RetrieveInfo("AssoAddress", "AssoID = '" & strVendorID & "' And CONVERT(INT,AddrType) = 1", "PaddingDays"))
            '' iPaddingDays = CommonFxn.Company.Company.Item("PaddingDays")

            ' ============= Load Data ======================================================================
            ' --- Get Customer's Default Values -----------------------------------
            strQry = " Select ISNULL(CurrencyID,'') As CurrencyID, ISNULL(PriceTermID,'') As PriceTermID,  " & _
                " ISNULL(PayTermID,'') As PayTermID, ISNULL(ShipViaID,'') As ShipViaID, " & _
                " ISNULL(SeasonID,'') As SeasonID,  ISNULL(ShipmenttermID,'') As ShipmenttermID " & _
                " From AssoHeader " & _
                " Where AssociateTypeID = '01' And pRowID = '" & strCustomerID & "' "
            '-------- Get Min Color For Customer And Vendor -----------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select ISNULL(Min(NewColorID),2) As NewColorID from AssoColor " & _
                " Where AssoID in ('" & strCustomerID & "', '" & strVendorID & "')"
            '-------- Get Customer's Vendor Code ----------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select TOP 1 CustomerCode From POHdr " & _
                " Where CustomerID = '" & cboCustomer.SelectedValue & "' " & _
                "       And VendorID = '" & strVendorID & "' " & _
                "       And CustomerCode <> '' " & _
                " Order by pRowID "
            '-------- Get QR Team Associated with the Vendor ----------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select ISNULL(MIN(SubTeamID),'') As QRID " & _
                " From TeamAssociate " & _
                " Where AssoMainID = '02' And AssoID = '" & strVendorID & "' "
            '-------- Load Applicable Team of the Business Unit --------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select sys.SubID As SubTeamType, ISNULL(MIN(td.SubTeamID),'') As SubTeamID " & _
                " From SysData22 sys " & _
                " Inner Join TeamDtl td on td.TeamHdrID = '" & cboTeam.SelectedValue & "' And td.UserType = sys.SubID " & _
                " Inner Join SubTeamHdr sh on sh.pRowID = td.SubTeamID And sh.recEnable = 1 " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                " Where sys.GenID='35' And sys.MainID='00' And sys.Priviledge = 1 " & _
                "        And ISNULL(ur.numVal1,sys.numVal1)=1 And ISNULL(ur.numVal2,sys.numVal2)=1 " & _
                " Group by sys.SubID Order by SubTeamType "
            '----------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            ' ==============================================================================================

            ' ============= Fill Data ======================================================================
            ' --- Get Customer's Default Values -----------------------------------
            If DataSet.Tables(0).Rows.Count > 0 Then
                For intLoop = 0 To strDefVal.Length - 1
                    strDefVal(intLoop) = DataSet.Tables(0).Rows(0).Item(intLoop)
                Next
            End If

            '-------- Get Customer's Vendor Code ----------------------------------
            If DataSet.Tables(2).Rows.Count > 0 Then strCustomersCode = DataSet.Tables(2).Rows(0).Item("CustomerCode")

            '-------- Set Applicable Teams ----------------------------------------
            strLRID = GetSubTeamID("02", DataSet.Tables(4))
            strQRID = GetSubTeamID("03", DataSet.Tables(4))
            strQPAID = GetSubTeamID("04", DataSet.Tables(4))
            strMSDID = GetSubTeamID("12", DataSet.Tables(4))
            strProcTeamID = GetSubTeamID("16", DataSet.Tables(4))
            strProdTeamID = GetSubTeamID("17", DataSet.Tables(4))
            strTestTeamID = GetSubTeamID("21", DataSet.Tables(4))
            strLabelTeamID = GetSubTeamID("22", DataSet.Tables(4))
            strPkgTeamID = GetSubTeamID("23", DataSet.Tables(4))
            '----------------------------------------------------------------------

            '-------- Get QR Team Associated with the Vendor ----------------------
            If DataSet.Tables(3).Rows.Count > 0 Then If Trim(DataSet.Tables(3).Rows(0).Item("QRID")) <> "" Then strQRID = DataSet.Tables(3).Rows(0).Item("QRID")
            '----------------------------------------------------------------------

            '-------- Set Currency ------------------------------------------------
            ' "Local Purchase Order" Or ("Local Sales Order" And "Customer->Currency Not Defined")
            If Val(strPOTypeID) = 76 Or (Val(strPOTypeID) = 26 And Trim(strDefVal(0)) = "") Then
                strDefVal(0) = CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.ID)
            ElseIf Trim(strDefVal(0)) = "" Then
                strDefVal(0) = CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.ID)
            End If
            If Val(strPOTypeID) = 41 Or blnVendorPrice Then
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~26")) > 0 Then
                    strPurCurrencyID = strDefVal(0)
                Else
                    strPurCurrencyID = CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.ID)
                End If
            End If
            '---------------------------------------------------------------------

            '-------- Set Status --------------------------------------------------
            strStatus = "00"
            If Not CheckPOStatus() Then
                strStatus = Format(CommonFxn.DivMod(Now().Day, 3) * 10, "00")
            ElseIf Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~06")) > 0 Then
                strQry = FrontObject.RetrieveInfo("SubTeamHdr", "pRowID = '" & cboMRTeam.SelectedValue & "'", "AutoApprovePO")
                If Val(strQry) < 1 Then
                    strStatus = Format(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~06")), "00")
                End If
            End If
            ' ---------------------------------------------------------------------

            ' -------- Get PO TnC -------------------------------------------------
            strTnC = GetPOTnC(strVendorID)
            ' ---------------------------------------------------------------------

            ' -------- Get PO Season-----------------------------------------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~05")) > 0 _
                    And Trim(strDefVal(4)) = "" Then
                strQry = "SeasonID is not null And CustomerID = '" & strCustomerID & "'"
                strDefVal(4) = FrontObject.RetrieveInfo("POHdr", strQry, "SeasonID", True, "ReciptDate Desc")
            End If
            ' ---------------------------------------------------------------------
            ' ==============================================================================================


            ' ============= Save Data ======================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to database, please Contact Administrator!")
                Exit Sub
            End If

            '-------- Save PO Header ----------------------------------------------
            strpRowID = CommonFxn.GenerateNewID("POHdr")


            ' ------- Added by Mohit on 12 Oct 2015 -------------------------------
            ' ------- Get PO Advance of any canceled PO of same customer ----------
            Dim dsTemp As DataSet
            Dim dblPOAdvance As Double = 0
            If blnPOAdvance And Val(Request("hdPOAdvanceYesNo")) = 1 Then ' PO Advance
                strQry = " Select vAdditionalCharges, pRowID From POHdr Where POHdr.Status = '50' And ISNULL(advPayment_Status,0) = 1 And POHdr.CustomerID = '" & strCustomerID & "'"
                dsTemp = CommonFxn.GetData(strQry)
                If Not dsTemp Is Nothing AndAlso dsTemp.Tables(0).Rows.Count > 0 Then
                    For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                        dblPOAdvance = dblPOAdvance + Val(dsTemp.Tables(0).Rows(i).Item("vAdditionalCharges"))
                        strQry = "Update POHdr Set advPayment_Status = 4, recDt = getDate(), advPayment_Adjustment_POID='" & strpRowID & "' Where pRowID = '" & Trim(dsTemp.Tables(0).Rows(i).Item("pRowID")) & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not Generate Purchase Order - Unable to adjust PO Advance Amount !!")
                            Exit Sub
                        End If
                    Next
                End If
            End If
            ' ---------------------------------------------------------------------


            strQry = " Insert into POHdr (pRowID, LocID, CommunityID, POType, IIPoNo, ReciptDate, " & _
                " BuyerPONo, BuyerPODt, VendorIssueDt, " & _
                " MRTeam, TeamID, QRID, LRID, QPAID, MSDID, ProcTeamID, ProdTeamID, TestTeamID, LabelTeamID, PkgTeamID, " & _
                " CompanyID, CustomerID, DeptID, BuyerID, VendorID, MerchID, ForwarderID, VendorBankID, " & _
                " CurrencyID, PriceTermID, PaymentID, ShipModeID, SeasonID, PurPaymentID, PurCurrencyID, " & _
                " CustomerCode, PaddingDays, Status, ColorID,POTnC, OrderType, ShipmentTerms, BillTo, ShipTo, " & _
                " recAddDt, recEnable, recDirty, recUser, recAddUser, vAdditionalCharges, advPayment_Status,FileNumber, advPayment_Date) " & _
                " Values('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '', '" & strPOTypeID & "', '" & FrontObject.removeZeros(strpRowID, 3) & "', getDate(), '', null, null, " & _
                " " & _
                " '" & cboMRTeam.SelectedValue & "', '" & cboTeam.SelectedValue & "', " & _
                " " & IIf(Trim(strQRID) = "", "Null", "'" & Trim(strQRID) & "'") & ", " & _
                " " & IIf(Trim(strLRID) = "", "Null", "'" & Trim(strLRID) & "'") & ", " & _
                " " & IIf(Trim(strQPAID) = "", "Null", "'" & Trim(strQPAID) & "'") & ", " & _
                " " & IIf(Trim(strMSDID) = "", "Null", "'" & Trim(strMSDID) & "'") & ", " & _
                " " & IIf(Trim(strProcTeamID) = "", "Null", "'" & Trim(strProcTeamID) & "'") & ", " & _
                " " & IIf(Trim(strProdTeamID) = "", "Null", "'" & Trim(strProdTeamID) & "'") & ", " & _
                " " & IIf(Trim(strTestTeamID) = "", "Null", "'" & Trim(strTestTeamID) & "'") & ", " & _
                " " & IIf(Trim(strLabelTeamID) = "", "Null", "'" & Trim(strLabelTeamID) & "'") & ", " & _
                " " & IIf(Trim(strPkgTeamID) = "", "Null", "'" & Trim(strPkgTeamID) & "'") & ", " & _
                " " & _
                " " & IIf(Trim(strCompanyID) = "", "Null", "'" & Trim(strCompanyID) & "'") & ", " & _
                " " & IIf(Trim(strCustomerID) = "", "Null", "'" & strCustomerID & "'") & ", " & _
                " " & IIf(Trim(strDeptID) = "", "Null", "'" & strDeptID & "'") & ", " & _
                " " & IIf(Trim(strBuyerID) = "", "Null", "'" & strBuyerID & "'") & ", " & _
                " " & IIf(Trim(strVendorID) = "", "Null", "'" & strVendorID & "'") & ", Null, " & _
                " " & IIf(Trim(strForwarderID) = "", "Null", "'" & strForwarderID & "'") & ", " & _
                " " & IIf(Trim(strVendorBankID) = "", "Null", "'" & strVendorBankID & "'") & ", " & _
                " " & _
                " " & IIf(Trim(strDefVal(0)) = "", "Null", "'" & strDefVal(0) & "'") & ", " & _
                " " & IIf(Trim(strDefVal(1)) = "", "Null", "'" & strDefVal(1) & "'") & ", " & _
                " " & IIf(Trim(strDefVal(2)) = "", "Null", "'" & strDefVal(2) & "'") & ", " & _
                " " & IIf(Trim(strDefVal(3)) = "", "Null", "'" & strDefVal(3) & "'") & ", " & _
                " " & IIf(Trim(strDefVal(4)) = "", "Null", "'" & strDefVal(4) & "'") & ", " & _
                " " & _
                " " & IIf(Trim(strDefVal(2)) = "", "Null", "'" & strDefVal(2) & "'") & ", " & _
                " " & IIf(Trim(strPurCurrencyID) = "", "Null", "'" & strPurCurrencyID & "'") & ", " & _
                " '" & Replace(strCustomersCode, "'", "''") & "', " & iPaddingDays & ", " & _
                " '" & strStatus & "', " & DataSet.Tables(1).Rows(0).Item("NewColorID") & ", " & _
                " '" & Replace(Trim(strTnC), "'", "''") & "', " & _
                " " & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~04")) & ", " & _
                " " & IIf(Trim(strDefVal(5)) = "", "Null", "'" & strDefVal(5) & "'") & ", " & _
                " " & IIf(Trim(strBillTo) = "", "Null", "'" & Trim(strBillTo) & "'") & ", " & _
                " " & IIf(Trim(strShipTo) = "", "Null", "'" & Trim(strShipTo) & "'") & ", " & _
                " getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "'," & _
                " " & dblPOAdvance & ", " & IIf(dblPOAdvance > 0, 1, 0) & ",'" & strCustomerPOFileNumber & "'," & " getDate() " & _
                ")"

            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "POHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate Purchase Order!!")
                Exit Sub
            End If

            'If Not CommonFxn.CodeGenerationLogic.GenerateNumber(IIf(Val(strPOTypeID) < 50, "21", "31"), strpRowID) Then
            '    CommonFxn.ExecuteQuery("Rollback Tran")
            '    ErrorCode2Msg("Could not Generate " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & "!!")
            '    Exit Sub
            'End If
            '---------------------------------------------------------------------

            '-------- Save Color Code Value ---------------------------------------
            strColorID = CommonFxn.GenerateNewID("AssoColor")
            strQry = " Insert into AssoColor (pRowID, LocID, AssoID, AssoType, NewColorID, recDirty, recEnable," & _
                     " RecUser,RecAddDt,RecDt ) Values ('" & strColorID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "','" & strpRowID & "', " & _
                     " '21', " & DataSet.Tables(1).Rows(0).Item("NewColorID") & ", " & _
                     " 1, 1, '" & CommonFxn.User.ID & "', getDate(), getdate())"
            If CommonFxn.ExecuteQuery(strQry, strColorID, "Insertion", "POColor") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Insert the Color Code!!")
                Exit Sub
            End If
            '---------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ' ==============================================================================================

            ErrorCode2Msg("")
            intCloseMe = 1
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = IIf(Trim(str0ErrCode) = "", False, True)
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
        Private Function CheckPOStatus() As Boolean
            If Trim(CommonFxn.GetCaptionValue(43)) = "" Then Return True
            If DateDiff(DateInterval.Day, CDate("1-Jan-2000"), CDate(CommonFxn.GetCaptionValue(43))) < 0 Then Return True
            If DateDiff(DateInterval.Day, CDate(CommonFxn.GetCaptionValue(43)), Now()) < 0 Then Return True
            Return False
        End Function
        Private Function GetPOTnC(ByVal str0VendorID As String) As String
            Dim strSQL As String
            Dim ds0 As DataSet

            ' -------- Load TnC --------------------------------------------------
            ' Get Last Terms And Condition for the Same vendor
            strSQL = " Select Top 1 POTnc " & _
                " From POHdr Where POTnc <> '' And VendorID = '" & str0VendorID & "' " & _
                " Order by recAdddt Desc "
            ds0 = CommonFxn.GetData(strSQL)
            If ds0.Tables(0).Rows.Count > 0 Then Return ds0.Tables(0).Rows(0).Item(0)
            '----------------------------------------------------------------------

            '-------- Get Last Terms And Condition for the any vendor ------------
            strSQL = " Select Top 1 POTnc " & _
                " From POHdr Where POTnc <> '' " & _
                " Order by recAdddt Desc "
            ds0 = CommonFxn.GetData(strSQL)
            If ds0.Tables(0).Rows.Count > 0 Then Return ds0.Tables(0).Rows(0).Item(0)
            '----------------------------------------------------------------------

            Return ""
        End Function
        Private Function GetSubTeamID(ByVal str0TeamType As String, ByVal dt0Team As DataTable) As String
            Dim dr0() As DataRow
            dr0 = dt0Team.Select("SubTeamType = '" & str0TeamType & "'")
            If dr0.Length > 0 Then Return dr0(0).Item("SubTeamID")
            Return ""
        End Function
        Private Function GetBuyer(ByVal str0CustomerID As String, ByVal str0DeptID As String) As String
            Dim strSQL As String
            Dim ds0 As DataSet

            ' -------- Load Buyer ------------------------------------------------
            strSQL = " Select ac.pRowID From AssoContact ac " & _
                " Where ac.AssoMainID = '01' And ac.recEnable=1 " & _
                "   And ac.AssoID = '" & Trim(str0CustomerID) & "' "
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~14")) = 1 Then
                strSQL &= " And ac.pRowID in (Select acr.AssoContactID From AssoContactRoles acr " & _
                    " Where acr.AssoID = ac.AssoID And acr.AssoContactID = ac.pRowID  And acr.RoleID = '01' " & _
                    " And acr.AssoDeptID " & IIf(Trim(str0DeptID) = "", " is null ", " = '" & Trim(str0DeptID) & "'") & " ) "
            ElseIf Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~14")) = 2 Then 'added by rajeev on 25-Jul-2018 for swadesh not selected buyer
                Return ""
            End If
            strSQL &= " Order by ac.pRowID Desc "
            ds0 = CommonFxn.GetData(strSQL)
            If ds0.Tables(0).Rows.Count > 0 Then Return ds0.Tables(0).Rows(0).Item(0)
            '----------------------------------------------------------------------

            Return ""
        End Function
        Private Function GetBillTo(ByVal str0CustomerID As String) As String
            Dim strSQL As String
            Dim ds0 As DataSet

            ' -------- Load ShipTo------------------------------------------------
            strSQL = " Select pRowID, DisplayName   From AssoAddress where AssoMainID = '01' " & _
                " And recEnable = 1 And AssoID = '" & Trim(str0CustomerID) & "' And AddrType < 30 "
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~74")) = 0 Then
                strSQL &= " UNION " & _
                        " Select '' As pRowID, '[Not Selected]' As DisplayName  "
            End If
            strSQL &= " Order By pRowID Asc "
            ds0 = CommonFxn.GetData(strSQL)
            If ds0.Tables(0).Rows.Count > 0 Then Return ds0.Tables(0).Rows(0).Item(0)
            '----------------------------------------------------------------------
            Return ""
        End Function
        Private Function GetShipTo(ByVal str0CustomerID As String) As String
            Dim strSQL As String
            Dim ds0 As DataSet

            ' -------- Load ShipTo------------------------------------------------
            strSQL = " Select pRowID, DisplayName   From AssoAddress where AssoMainID = '01' " & _
                " And recEnable = 1 And AssoID = '" & Trim(str0CustomerID) & "' And AddrType < 30 "
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~73")) = 0 Then
                strSQL &= " UNION " & _
                    " Select '' As pRowID, '[Not Selected]' As DisplayName  "
            End If
            strSQL &= " Order By pRowID Asc "
            ds0 = CommonFxn.GetData(strSQL)
            If ds0.Tables(0).Rows.Count > 0 Then Return ds0.Tables(0).Rows(0).Item(0)
            '----------------------------------------------------------------------
            Return ""
        End Function

        Private Function GetAssoAddress(ByVal str0AssoType As String, ByVal str0AssoID As String, ByVal str0AddrType As String) As String
            Dim strSQL As String
            Dim ds0 As DataSet

            ' -------- Load Address ----------------------------------------------
            strSQL = " Select Top 1 ac.pRowID From AssoAddress ac " & _
                " Where ac.AssoMainID = '" & str0AssoType & "' And ac.recEnable=1 " & _
                "   And ac.AssoID = '" & Trim(str0AssoID) & "' " & _
                "   And ac.AddrType in (" & Trim(str0AddrType) & ") " & _
                " Order by ac.ShipToSeq "
            ds0 = CommonFxn.GetData(strSQL)
            If ds0.Tables(0).Rows.Count > 0 Then Return ds0.Tables(0).Rows(0).Item(0)
            '----------------------------------------------------------------------

            Return ""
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
            sbScript.Append(" InitJS('POADDENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            ''------------------Script for Auto Complete Vendor Added By Niraj 27 May 2015-----------------------------''

            sbScript.Append("   $(document).ready(function () { " & vbNewLine)
            sbScript.Append("   SearchVendor();" & vbNewLine)
            sbScript.Append("   });   function SearchVendor() {" & vbNewLine)
            '' sbScript.Append("   $('.autosuggest').autocomplete({" & vbNewLine)
            sbScript.Append("   $('#hdVendor').autocomplete({" & vbNewLine)
            sbScript.Append("   source: function (request, response) {" & vbNewLine)
            sbScript.Append("  $.ajax({" & vbNewLine)
            sbScript.Append("    url: '../Sampling/WebService.asmx/GetVendor'," & vbNewLine)
            sbScript.Append("    data: ""{'prefix':'"" + document.getElementById('hdVendor').value + ""'}"", " & vbNewLine)
            sbScript.Append("    dataType: 'json', " & vbNewLine)
            sbScript.Append("    type: 'POST'," & vbNewLine)
            sbScript.Append("    contentType: 'application/json; charset=utf-8'," & vbNewLine)
            sbScript.Append("    success: function (data) { " & vbNewLine)
            sbScript.Append("    response($.map(data.d, function (item) {" & vbNewLine)
            sbScript.Append("    return {" & vbNewLine)
            sbScript.Append("    label: item.split('|')[0]," & vbNewLine)
            sbScript.Append("    val: item.split('|')[1]" & vbNewLine)
            sbScript.Append("          }" & vbNewLine)
            sbScript.Append("      }))" & vbNewLine)
            sbScript.Append("    }," & vbNewLine)
            sbScript.Append("    error: function (response) {" & vbNewLine)
            sbScript.Append("    alert(response.responseText);" & vbNewLine)
            sbScript.Append("    }," & vbNewLine)
            sbScript.Append("   failure: function (response) {" & vbNewLine)
            sbScript.Append("   alert(response.responseText); " & vbNewLine)
            sbScript.Append("        } " & vbNewLine)
            sbScript.Append("     }); " & vbNewLine)
            sbScript.Append("   }," & vbNewLine)
            sbScript.Append("    select: function (e, i) {" & vbNewLine)
            sbScript.Append("   $('#hdVendorID').val(i.item.val);" & vbNewLine)
            ''sbScript.Append("   $('#hdVendor').val(i.item.label);" & vbNewLine)
            sbScript.Append("  }, " & vbNewLine)
            sbScript.Append("  minLength: 1" & vbNewLine)
            sbScript.Append("  }) " & vbNewLine)
            sbScript.Append("  }; " & vbNewLine)


            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
