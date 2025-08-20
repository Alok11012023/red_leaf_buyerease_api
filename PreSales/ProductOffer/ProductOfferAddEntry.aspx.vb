Namespace BuyerEaseBH

    Partial Class ProductOfferAddEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtCompany, dtDtl, dtSize, dtItemDtl, dtTnAMst, dtPOTnA, dtEnclosure, dtItemHdr, _
             dtMR As DataTable
        Public dtCust, dtEnquiry, dtItem As DataTable
        Public dr(), drSz(), drSzVal(), Ndr As DataRow
        Public drTemp() As DataRow

        Public strOptionID, strPOTypes, strPOTypesDescr, strpRowID, strRemoveStatus, strQry, strCommunityID, strValue As String
        Public strCommDescr, strPOTypeID, strPOTypeDescr, strPOEncl, strAuditLog As String
        Public intCompanyCount, intDtFormat, intMode, intButton, intCloseMe As Integer
        Public blnItemDirty, blnShowCompany, blnShowPOCatg, blnShowCustomer, blnShowVendor As Boolean
        'Enquiry Module Merge (05May15 DK)
        Public strEnquryID, strBuyerID, strEnquryRef, StrEnquirybuyerID As String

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
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strPOTypes = Trim(Request("POTypes"))
            strPOTypeID = Trim(Request("POType"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))

            'Enquiry Module Merge (05May15 DK)
            strEnquryID = Request("EnquryID")
            If strEnquryID <> "" Then
                strEnquryRef = Trim(FrontObject.removeZeros(strEnquryID, 5))
            End If
            'Enquiry Module Merge (05May15 DK)

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            strPOTypesDescr = "Adding Product Offer"

            If CommonFxn.User.ContactType > 0 Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                Exit Sub
            End If
            intCompanyCount = Val(FrontObject.RetrieveInfo("AssoHeader", "AssociateTypeID = '91'", "Count(*)"))
            blnShowCompany = True ''Val(strPOTypeID) > 10 Or intCompanyCount > 1
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40

            If Not IsPostBack Then
                LoadMRTeam()
                'Enquiry Module Merge (05May15 DK)
                If strEnquryID <> "" Then
                    LoadEnqury()
                End If
                cboMRTeam_SelectedIndexChanged(sender, e)
            End If

            btnSubmit.Attributes.Add("onclick", "return CallSubmitButton()")

            Me.Title = strPOTypesDescr

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        'Enquiry Module Merge (05May15 DK)
        Private Sub LoadEnqury()
            Dim strQry As String
            strQry = "select pRowID,FirstName+' '+LastName as Buyer,isNull(JobPosition,'') as JobPosition,Isnull(Email,'') as Email,IsNull(PhoneNo,'') as PhoneNo,Isnull(Address,'') as Address,IsNull(CountryCode,'') as CountryCode from Enqury where pRowID=(select max(userID) from carthdr where prowid='" & strEnquryID & "')"
            DataSet = CommonFxn.GetData(strQry)
            dtEnquiry = DataSet.Tables(0)

        End Sub

        Private Function Checkbuyer() As Boolean
            Dim strQry As String
            'strQry = " select pRowID,Email from Assocontact where rTrim(Ltrim(Email))='" & Trim(dtEnquiry.Rows(0).Item("Email")) & "'"
            'Change By Deepak(4Feb 2015)
            strQry = " select pRowID,Email from Assocontact where Isnull(BuyerID,'')='" & Trim(dtEnquiry.Rows(0).Item("pRowID")) & "'"
            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables(0).Rows.Count > 0 Then
                strBuyerID = Trim(DataSet.Tables(0).Rows(0)("pRowID").ToString())
                Return False
                Exit Function
            End If

            Return True
        End Function

        Private Sub LoadMRTeam()
            Dim strQry As String
            strQry = "EXEC Team_LoadSubTeamList @UserID='" & Trim(CommonFxn.User.ID) & "', @UserType='01'"
            DataSet = CommonFxn.GetData(strQry)
            dtMR = DataSet.Tables(0)
            If DataSet.Tables(0).Rows.Count > 0 Then
                FrontObject.FillDropDown(cboMRTeam, DataSet.Tables(0))
            End If
            cboMRTeam.Visible = cboMRTeam.Items.Count > 1
        End Sub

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
                " Where ah.AssociateTypeID = '01' and ah.recenable=1 " 'here receNABLE added by Vivek for ACbrother request on 02-Mar-2016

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
            Dim intLoop As Integer
            Dim strCustomerID, strVendorID, strCompanyID, strDeptID, strBuyerID, strVendorBankID, strDefVal(7) As String

            strCustomerID = "" : strVendorID = "" : strCompanyID = "" : strDeptID = "" : strBuyerID = "" : strVendorBankID = ""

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
            strBuyerID = GetBuyer(strCustomerID, strDeptID)
            strVendorBankID = GetAssoAddress(strVendorID, "'35'")

            'Enquiry Module Merge (05May15 DK)---Start
            If Trim(Request("hdEnquryID")) <> "" Then
                LoadEnqury()
                If Checkbuyer() Then
                    If Not SaveBuyer() Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                    End If
                End If
            Else
                strBuyerID = GetBuyer(strCustomerID, strDeptID)
            End If
            'Enquiry Module Merge (05May15 DK)---End

            ' ==============================================================================================

            ' ============= Load Data ======================================================================
            ' --- Get Customer's Default Values -----------------------------------
            
            strQry = " Select ISNULL(AssoHeader.CurrencyID,'') As CurrencyID, ISNULL(AssoHeader.PriceTermID,'') As PriceTermID,  " & _
                " ISNULL(AssoHeader.PayTermID,'') As PayTermID, ISNULL(AssoHeader.ShipViaID,'') As ShipViaID, " & _
                " ISNULL(AssoHeader.SeasonID,'') As SeasonID,  ISNULL(AssoHeader.ShipmenttermID,'') As ShipmenttermID, " & _
                " ISNULL(AssoAddress.PortofDischargeID,'') As PortofDischargeID, " & _
                IIf(Trim(strVendorID) <> "", "ISNULL(gdLanding.PortofDischargeID,'') As PortofLanding ", "'' As PortofLanding") & _
                " From AssoHeader " & _
                " Left Join AssoAddress on AssoHeader.pRowID = AssoAddress.AssoID And AddrType = '01'" & _
                IIf(Trim(strVendorID) <> "", "Left Join AssoAddress gdLanding on gdLanding.AssoID = '" & strVendorID & "' And gdLanding.AddrType = '01'", "") & _
                " Where AssoHeader.AssociateTypeID = '01' And AssoHeader.pRowID = '" & strCustomerID & "' "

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
            'If strVendorID = "" Then ReDim strDefVal(6)
            If DataSet.Tables(0).Rows.Count > 0 Then
                For intLoop = 0 To strDefVal.Length - 1
                    strDefVal(intLoop) = DataSet.Tables(0).Rows(0).Item(intLoop)
                Next
            End If


            '-------- Set Currency ------------------------------------------------
            strDefVal(0) = CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.ID)
            '---------------------------------------------------------------------

            ' -------- Get Season-----------------------------------------------
            strQry = "SeasonID is not null And CustomerID = '" & strCustomerID & "'"
            strDefVal(4) = FrontObject.RetrieveInfo("Product_OfferHdr", strQry, "SeasonID", True, "recAddDt Desc")
            ' ---------------------------------------------------------------------

            ' ==============================================================================================

            ' ============= Save Data ======================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to database, please Contact Administrator!")
                Exit Sub
            End If

            '-------- Save Purchase Offer Header ----------------------------------------------
            strpRowID = CommonFxn.GenerateNewID("Product_OfferHdr")
            strQry = " Insert into Product_OfferHdr (pRowID, LocID, CommunityID, CompanyID, CustomerID, VendorID, VendorBankID, " & _
                     " DeptID, MRTeam, TeamID, OfferSrNo, OfferNo, BuyerID, OfferName, OfferDt, OfferValidDt, " & _
                     " SeasonID, CurrencyID, PriceTermID, PaymentID, ShipmentDateTerm,DischargePort, ShipmentPort, " & _
                     " OfferRemarks, ShowCurrency, " & _
                     " ShowVendor, Status, recEnable, recDirty, recAddUser, recAddDt, recDt, recUser,POTypeID,EnquiryID) " & _
                " Values('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '', " & _
                " " & IIf(Trim(strCompanyID) = "", "Null", "'" & Trim(strCompanyID) & "'") & ", " & _
                " " & IIf(Trim(strCustomerID) = "", "Null", "'" & strCustomerID & "'") & ", " & _
                " " & IIf(Trim(strVendorID) = "", "Null", "'" & strVendorID & "'") & ",  " & _
                " " & IIf(Trim(strVendorBankID) = "", "Null", "'" & strVendorBankID & "'") & ", " & _
                " " & IIf(Trim(strDeptID) = "", "Null", "'" & strDeptID & "'") & ", " & _
                " '" & cboMRTeam.SelectedValue & "', '" & cboTeam.SelectedValue & "', 0, '', " & _
                " " & _
                " '" & strBuyerID & "', '', getdate(), null, " & _
                " " & IIf(Trim(strDefVal(4)) = "", "Null", "'" & strDefVal(4) & "'") & ", " & _
                " " & IIf(Trim(strDefVal(0)) = "", "Null", "'" & strDefVal(0) & "'") & ", " & _
                " " & IIf(Trim(strDefVal(1)) = "", "Null", "'" & strDefVal(1) & "'") & ", " & _
                " " & IIf(Trim(strDefVal(2)) = "", "Null", "'" & strDefVal(2) & "'") & "," & _
                " " & IIf(Trim(strDefVal(5)) = "", "Null", "'" & strDefVal(5) & "'") & "," & _
                " " & IIf(Trim(strDefVal(6)) = "", "Null", "'" & strDefVal(6) & "'") & "," & _
                " " & IIf(Trim(strDefVal(7)) = "", "Null", "'" & strDefVal(7) & "'") & "," & _
                "'', 1, " & _
                " " & _
                " 1, '00',  1, 0, '" & CommonFxn.User.ID & "', getdate(), getdate(), '" & CommonFxn.User.ID & "'," & _
                " '" & strPOTypeID & "','" & Trim(Request("hdEnquryID")) & "')"

            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "Product_OfferHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate !!")
                Exit Sub
            End If

            If Not CommonFxn.CodeGenerationLogic.GenerateNumber("15", strpRowID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                'ErrorCode2Msg("Could not Generate " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(strOptionID = "90001000", "72~15~15", "72~18~18")) & "!!"))
                Exit Sub
            End If

            'Enquiry Module Merge (05May15 DK)---Start
            If Trim(Request("hdEnquryID")) <> "" Then
                If Not SaveItem() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
                If Not UpdateCartHdr() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            End If
            'Enquiry Module Merge (05May15 DK)---End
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

        Private Function GetAssoAddress(ByVal str0AssoID As String, ByVal str0AddrType As String) As String
            Dim strSQL As String
            Dim ds0 As DataSet

            ' -------- Load Address ----------------------------------------------
            strSQL = " Select Top 1 ac.pRowID From AssoAddress ac " & _
                " Where ac.recEnable=1 " & _
                "   And ac.AssoID = '" & Trim(str0AssoID) & "' " & _
                "   And ac.AddrType in (" & Trim(str0AddrType) & ") " & _
                " Order by ac.ShipToSeq "
            ds0 = CommonFxn.GetData(strSQL)
            If ds0.Tables(0).Rows.Count > 0 Then Return ds0.Tables(0).Rows(0).Item(0)
            '----------------------------------------------------------------------

            Return ""
        End Function

        Private Function SaveBuyer() As Boolean
            Dim strpNewRowID, strCustomerID, strCompanyID, strDeptID, strQry As String
            strQry = "" : strCustomerID = "" : strCompanyID = "" : strDeptID = ""
            If blnShowCustomer Then
                If cboCustomer.Items.Count > 0 Then
                    strCustomerID = cboCustomer.SelectedValue
                End If
                strDeptID = Trim(Request("cboDept"))
            Else
                strCustomerID = strCompanyID
            End If
            strpNewRowID = CommonFxn.GenerateNewID("AssoContact")
            strQry = " INSERT INTO AssoContact(pRowID,LocID,AssoID,AssoType,AssoMainID,ContType,Name,DisplayName,Designation,DeptID,Email, " & _
                "MobileNo ,ResiAddress,CountryID,recDirty,recEnable,recUser,recAddDt,recDt,fax,BuyerID) " & _
            " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
            " " & IIf(Trim(strCustomerID) = "", "Null", "'" & strCustomerID & "'") & ",'01','01','22', " & _
            " " & IIf(Trim(dtEnquiry.Rows(0).Item("Buyer")) = "", "Null", "'" & Replace(dtEnquiry.Rows(0).Item("Buyer"), "'", "''") & "'") & ", " & _
            " " & IIf(Trim(dtEnquiry.Rows(0).Item("Buyer")) = "", "Null", "'" & Replace(dtEnquiry.Rows(0).Item("Buyer"), "'", "''") & "'") & ", " & _
            " '" & dtEnquiry.Rows(0).Item("JobPosition") & "', " & _
            " '" & strDeptID & "', " & _
            " '" & dtEnquiry.Rows(0).Item("Email") & "', " & _
            " '" & dtEnquiry.Rows(0).Item("PhoneNo") & "', " & _
            " '" & Replace(dtEnquiry.Rows(0).Item("Address"), "'", "''") & "', " & _
            " '" & dtEnquiry.Rows(0).Item("CountryCode") & "', " & _
            " 1,1,'" & CommonFxn.User.ID & "',getdate(),getdate(),'','" & Trim(dtEnquiry.Rows(0).Item("pRowID")) & "')"

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                ErrorCode2Msg("Could not Insert Buyer")
                Return False
            End If
            strBuyerID = strpNewRowID


            Return True
            ''''''''''''''''''''''''End Save Item'''''''''''''''''''

        End Function
        Private Function SaveItem() As Boolean
            Dim strpNewRowID, strQry, strQuery, strNewSRDtlID, strduplicate, strExistingItem As String
            Dim intLoop As Integer
            Dim dsVendor As DataSet = New DataSet()
            Dim blnSrRate, bNew As Boolean
            Dim dtSR, dtSrRate, dtItemCheck As DataTable

            strQry = "" : strpNewRowID = "" : strQuery = "" : strNewSRDtlID = ""
            blnSrRate = False : bNew = False

            strQry = "   SELECT '' pRowID,im.itemNo, ISNULL(im.IntroCode, '') As IntroCode, ISNULL(replace(left(LTRIM(RTRIM (im.ItemDescr)),50),'''',''),'')  as " & _
                      " 'Particulars',ISNULL(ItemDL.ItemPrice,'') as 'Rate', ISNULL(ItemDL.Qty,'') as 'Qty','' as 'EOQ', '' " & _
                      " as 'ColorID', '' as 'Color',ISNULL(GenP.NumVal2,0) As IsColor,'' as 'StyleRefNo', '' as 'SampleRequestID', " & _
                      " ItemDL.ItemID as StyleID,  0 As recDirty, 0 as RemoveFlag,'' as Finish, 0 as InnerQty, 0 as MasterQty, " & _
                      " ISNULL(im.CBM,0) as CBM,im.Weight,(Case WHEN ISNULL(im.WeightUnit,0) = 0 THEN 'Kgs' ELSE 'Lbs' END)as " & _
                      " WeightUnit,'' as Remarks, ISNULL(genCompose.MainDescr,'') as composdescr,IsNull(im.ComposID,'') As " & _
                      " ComposID,'' As VendorID,'' as Vendor, '' As PriceListDetails  FROM cartItemDtl ItemDL " & _
                      " Inner Join carthdr Hdr on Hdr.pRowID=ItemDL.cartHdrID " & _
                      " Inner Join ItemMst im on im.pRowID=ItemDL.ItemID " & _
                      " Left outer join GenMst GenP On Genp.pGenRowID = im.ProdID And GenP.GenID ='035' " & _
                      " Left Join GenMst genCompose on genCompose.pGenRowID = Im.ComposID " & _
                      " Where ItemDL.cartHdrID = '" & Trim(Request("hdEnquryID")) & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtItem = DataSet.Tables(0)
            For intCount1 = 0 To dtItem.Rows.Count - 1
                If Trim(dtItem.Rows(intCount1).Item("VendorID")) = "" And Trim(dtItem.Rows(intCount1).Item("SampleRequestID")) <> "" Then
                    strQry = "Select Ven.pRowID as VendorID,ISNULL(Ven.DisplayName,'') as Vendor " & _
                        " From  Join AssoHeader Ven On Ven.pRowID = '" & Trim(Request("hdVendorID")) & "' "

                    dsVendor = CommonFxn.GetData(strQry)
                    dtItem.Rows(intCount1).Item("VendorID") = Trim(dsVendor.Tables(0).Rows(0)("VendorID"))
                    dtItem.Rows(intCount1).Item("Vendor") = Trim(dsVendor.Tables(0).Rows(0)("Vendor"))

                End If
                strduplicate = strduplicate + dtItem.Rows(intCount1).Item("StyleID") + "__"
                strExistingItem = strExistingItem + "," + "'" + dtItem.Rows(intCount1).Item("StyleID") + "'"
            Next

            For intLoop = 0 To dtItem.Rows.Count - 1
                strpNewRowID = CommonFxn.GenerateNewID("Product_OfferDtl")
                bNew = True
                strQry = "Insert into Product_OfferDtl " & _
                " (pRowID, LocID, OfferHdrID, Particulars, StyleID, ColorID,SampleRequestID,Qty,Rate,Finish, InnerQty, MasterQty, CBM, Remarks, recEnable, recUser, ComposID,Weight,VendorID) " & _
                " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strpRowID & "', " & _
                " " & IIf(Trim(dtItem.Rows(intLoop).Item("Particulars")) = "", "Null", "'" & Replace(dtItem.Rows(intLoop).Item("Particulars"), "'", "''") & "'") & ", " & _
                " '" & dtItem.Rows(intLoop).Item("StyleID") & "', " & _
                " '" & dtItem.Rows(intLoop).Item("ColorID") & "', " & _
                " " & IIf(dtItem.Rows(intLoop).Item("SampleRequestID") <> "", "'" & dtItem.Rows(intLoop).Item("SampleRequestID") & "'", "Null") & ", " & _
                " " & dtItem.Rows(intLoop).Item("Qty") & ", " & _
                " " & dtItem.Rows(intLoop).Item("Rate") & ", " & _
                " '" & Replace(dtItem.Rows(intLoop).Item("Finish"), "'", "''") & "', " & _
                " " & dtItem.Rows(intLoop).Item("InnerQty") & ", " & _
                " " & dtItem.Rows(intLoop).Item("MasterQty") & ", " & _
                " " & dtItem.Rows(intLoop).Item("CBM") & ", " & _
                " '" & Replace(dtItem.Rows(intLoop).Item("Remarks"), "'", "''") & "', " & _
                " 1, '" & CommonFxn.User.ID & "', " & IIf(Trim(dtItem.Rows(intLoop).Item("ComposID")) = "", "Null", "'" & Replace(dtItem.Rows(intLoop).Item("ComposID"), "'", "''") & "'") & "," & _
                " " & Replace(dtItem.Rows(intLoop).Item("Weight"), "'", "''") & ", " & _
                " " & IIf(Trim(dtItem.Rows(intLoop).Item("VendorID")) = "", "Null", "'" & Replace(dtItem.Rows(intLoop).Item("VendorID"), "'", "''") & "'") & ")"

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                    Return False
                Else

                End If

            Next
            Return True
            ''''''''''''''''''''''''End Save Item'''''''''''''''''''

        End Function
        Private Function UpdateCartHdr() As Boolean
            Dim strpNewRowID, strQry, strQuery, strNewSRDtlID As String
            Dim intLoop As Integer
            Dim dsVendor As DataSet = New DataSet()
            Dim blnSrRate, bNew As Boolean


            strQry = "" : strpNewRowID = "" : strQuery = "" : strNewSRDtlID = ""
            blnSrRate = False : bNew = False


            For intLoop = 0 To dtItem.Rows.Count - 1

                bNew = True
                strQry = " Update cartHdr set isRequestSent=1 where pRowID='" & Trim(Request("hdEnquryID")) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                    Return False
                Else

                End If

            Next
            Return True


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
            sbScript.Append(" InitJS('PRODUCTOFFERADDENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- Call Submit ----------------------------------------------------- 
            sbScript.Append("function CallSubmitButton() {" & vbNewLine)
            'If blnShowVendor Then
            '    sbScript.Append("   if(IsBlank(GetValueByID('hdVendor'))) { " & vbNewLine)
            '    sbScript.Append("       alert('Please select Vendor!');" & vbNewLine)
            '    sbScript.Append("       return false;" & vbNewLine)
            '    sbScript.Append("   }" & vbNewLine)
            'End If
            sbScript.Append("   SetAttributeByID('cboDept', 'cbo', 'disabled', false);" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------   

            '' ---- Call Form -------------------------------------------------------
            sbScript.Append("function CallForms() {" & vbNewLine)
            sbScript.Append("   var jCustID='';" & vbNewLine)
            sbScript.Append("   if(GetObjectByID('" & cboCustomer.ClientID & "') != null) jCustID = GetValueByID('" & cboCustomer.ClientID & "');" & vbNewLine)
            sbScript.Append("   else if(GetObjectByID('hdCustomerID') != null) jCustID = GetValueByID('hdCustomerID');" & vbNewLine)
            sbScript.Append("   if (!IsBlank(jCustID)) " & vbNewLine)
            sbScript.Append("       jsCallMasterForm('CUS', jCustID);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ---------------------------------------------------------------------- 

            ' ----------------------------------------------------------------------  
            sbScript.Append("function Buy(id, id_type, buy) {" & vbNewLine)
            sbScript.Append("   this.id = id;" & vbNewLine)
            sbScript.Append("   this.id_type = id_type;" & vbNewLine)
            sbScript.Append("   this.buy = buy;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            sbScript.Append("BuyArray = new Array(" & vbNewLine)

            Dim i As Integer
            If cboMRTeam.Items.Count > 0 And cboTeam.SelectedValue <> "" Then
                If Not IsNothing(dtCust) Then
                    For i = 0 To dtCust.Rows.Count - 1
                        sbScript.Append("new Buy(" & Chr(34) & dtCust.Rows(i).Item("CustomerID") & Chr(34) & "," _
                            & Chr(34) & dtCust.Rows(i).Item("DeptID") & Chr(34) & "," _
                            & Chr(34) & dtCust.Rows(i).Item("DeptDescr") & Chr(34) & ")" _
                            & IIf(i <> dtCust.Rows.Count - 1, ", ", ""))
                    Next
                End If
            End If

            sbScript.Append(");" & vbNewLine)
            ' ----------------------------------------------------------------------  

            ' ----------------------------------------------------------------------  
            sbScript.Append("function Customer(xobj) {" & vbNewLine)
            sbScript.Append("   var j=0, sel_type_index, temp;" & vbNewLine)
            sbScript.Append("   sel_type_index = xobj;" & vbNewLine)
            sbScript.Append("   for(i = GetObjectByID('cboDept').options.length; i >= 0; i--) " & vbNewLine)
            sbScript.Append("       GetObjectByID('cboDept').options[i] = null; " & vbNewLine)

            sbScript.Append("   for(i = 0; i < BuyArray.length; i++) {" & vbNewLine)
            sbScript.Append("       if(BuyArray[i].id==sel_type_index) {" & vbNewLine)
            sbScript.Append("           GetObjectByID('cboDept').options[j] = new Option(BuyArray[i].buy);	" & vbNewLine)
            sbScript.Append("           GetObjectByID('cboDept').options[j].value = BuyArray[i].id_type;" & vbNewLine)
            sbScript.Append("           j++;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   SetAttributeByID('cboDept', 'cbo', 'disabled', (GetObjectByID('cboDept').options.length < 2));" & vbNewLine)
            sbScript.Append("   SetAttributeByID('cboDept', 'cbo', 'visibility', ((GetObjectByID('cboDept').options.length < 1) ? 'hidden' : ''));" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------  

            '' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            sbScript.Append("SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            If intCloseMe = 1 Then
                sbScript.Append("   parent.location = jRootPath + '/PreSales/ProductOffer/ProductOfferEntry.aspx?OptionID=" & strOptionID & "&intmode=2&pRowID=" & strpRowID & "';" & vbNewLine)
                sbScript.Append("   return;" & vbNewLine)
            End If
            If cboMRTeam.Items.Count > 0 And blnShowCustomer Then
                sbScript.Append("   if(GetObjectByID('" & cboCustomer.ClientID & "') != null)" & vbNewLine)
                sbScript.Append("       Customer(GetValueByID('" & cboCustomer.ClientID & "'));" & vbNewLine)
                sbScript.Append("   else if(GetObjectByID('hdCustomerID') != null && !IsBlank(GetValueByID('hdCustomerID')))" & vbNewLine)
                sbScript.Append("       Customer(GetValueByID('hdCustomerID'));" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(560, 440, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region


    End Class

End Namespace
