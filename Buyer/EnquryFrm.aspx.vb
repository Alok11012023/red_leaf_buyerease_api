Imports System.Data.SqlClient
Imports System.Data
Imports System.Collections.Generic

Namespace BuyerEaseBH


    Partial Class EnquryFrm
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dtitemdtl As DataTable = New DataTable
        Public Dtbuyer As DataTable = New DataTable
        Public blnProceedWithLogin, isAccoutActivation, isAutoApproval As Boolean
        Public IsblnSave As Boolean = False
        Public ApplicationPAth, strQry, strCountryID, strEnqueryHdrID, strCartItemDtlID, url, strBuyerID, strCartHdrID, sBuyerID, strPassWordGenerate As String
        Public CartCollection As Dictionary(Of String, Integer)
        Public isCartCollection, intMode As Integer
        Public dtHdr As DataTable
        Public DataSet As DataSet

        Public POFxn As POClass
        Public dtCompany, dtDtl, dtSize, dtTnAMst, dtPOTnA, dtEnclosure, dtItemHdr, _
             dtMR As DataTable
        Public dtCust As DataTable
        Public dr(), drSz(), drSzVal(), Ndr As DataRow
        Public drTemp() As DataRow

        Public strOptionID, strPOTypes, strPOTypesDescr, strpRowID, strRemoveStatus, strCommunityID As String
        Public strCommDescr, strPOTypeID, strPOTypeDescr, strPOEncl, strAuditLog, strValue, strToolTip As String
        Public intCompanyCount, intDtFormat, intButton, intCloseMe, intVendorHelp As Integer
        Public blnItemDirty, blnShowCompany, blnShowPOCatg, blnShowCustomer, blnShowVendor, blnVendorPrice, blnPOAdvance, blnFromMaster, blnFromNormal As Boolean

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub

        Private Sub Page_PreInit(ByVal sender As Object, ByVal e As EventArgs) Handles Me.PreInit

        End Sub

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            ''CODEGEN: This method call is required by the Web Form Designer
            ''Do not modify it using the code editor.

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region "Load Form"
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load, Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(EnquryFrm))

            IsblnSave = False
            btnUpdate.Visible = False

            Dim str, arr() As String
            isCartCollection = 0
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            intMode = 0
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            'Buyer Profile---------------By Deepak 15 Jan 2015
            'Open Mode 3 Means:-- Buyer Update Profile,Open Mode 4 Means:--Admin Login Buyer Insert Update
            intMode = Val(Request("OpenMode"))


            If CommonFxn.User.LoggedIn Then
                intMode = 4
            End If
            'Buyer Profile---------------By Deepak 15 Jan 2015


            ApplicationPAth = Request.PhysicalApplicationPath
            Dim objConection As OutsideCon = New OutsideCon(ApplicationPAth)
            objConection.MakeConnectionFRomOutSide(ApplicationPAth)
            isAccoutActivation = ActivateAccount()
            If isAccoutActivation Then
                tblheader.Style("display") = "none"
                tblFooter.Style("display") = "none"
            End If
            isAutoApproval = Val(objConection.GetRulesNPolicies("79~02~58")) <= 0
            blnFromMaster = CommonFxn.GetOption("900011021")
            blnFromNormal = CommonFxn.GetOption("301026003")
            'Put user code to initialize the page here
            If Not Page.IsPostBack Then
                objConection.FillCountry(cboCountry, "", "", "-- Please Select --")
                objConection.FindDropDown(cboCountry, strCountryID)
                FrontObject.FillGenDef(cboEnqSource, "580", "", "", "-- Please Select --")
            End If
            If cboCountry.Items.Count > 0 Then strCountryID = cboCountry.SelectedValue
            'Str = System.Web.HttpContext.Current.Request.UrlReferrer.ToString()
            'arr = Str.Split("/")
            url = "../Helps/HelpForm.aspx"
            strBuyerID = Request("pRowID")
            If strBuyerID <> "" Then btnSave.Visible = False
            Dim ExtraParam As String = Request("ExtraParam")
            If ExtraParam <> "1" Or strBuyerID <> "" Then
                If Not (IsNothing(Session("ShoppingCart"))) Then
                    CartCollection = Session("ShoppingCart")
                    intMode = 2
                    GetItem()
                    isCartCollection = CartCollection.Count

                End If
            End If
            LoadData()
            If Not IsPostBack Then
                LoadMRTeam()
                cboMRTeam_SelectedIndexChanged(sender, e)
            End If
            Me.Title = "Buyer Enquiry"
        End Sub

#End Region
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
#Region "loadData"
        Sub LoadData()
            Dim dRow As DataRow
            Dim pOutSideCon As OutsideCon = New OutsideCon(ApplicationPAth)
            Dim Location As String = pOutSideCon.Location(ApplicationPAth)
            strQry = " Select pRowID,LocID,FirstName,IsNull(LastName,'') as LastName,IsNull(Email,'') as Email,IsNull(JobPosition,'') " & _
                   " as JobPosition, Isnull(CompanyName,'') as CompanyName, Isnull(CountryCode,'') as CountryCode, Isnull(PhoneNo,'')  " & _
                   " as PhoneNo,Isnull(State,'') as State, Isnull(City,'') as City,Isnull(Zip,'') as Zip,Isnull(Address,'') as Address, " & _
                   " Isnull(Industry,'') as Industry, Isnull(BusinessNature,'') as BusinessNature,Isnull(Profile,'') as Profile, Isnull(Subject,'') " & _
                   " as Subject, Isnull(Message,'') as Message, Isnull(Password,'') As Password , EnquiryDt from enqury  " & _
                     " where pRowId='" & strBuyerID & "' "
            Dtbuyer = pOutSideCon.GetData(strQry).Tables(0)
            If Dtbuyer.Rows.Count < 1 Then
                strBuyerID = ""
                dRow = Dtbuyer.NewRow()
                dRow.Item("pRowID") = "" : dRow.Item("LocID") = ""
                dRow.Item("FirstName") = "" : dRow.Item("LastName") = ""
                dRow.Item("Email") = "" : dRow.Item("JobPosition") = ""
                dRow.Item("CompanyName") = "" : dRow.Item("CountryCode") = ""
                dRow.Item("PhoneNo") = "" : dRow.Item("State") = ""
                dRow.Item("City") = "" : dRow.Item("Zip") = ""
                dRow.Item("Address") = "" : dRow.Item("Industry") = ""
                dRow.Item("BusinessNature") = "" : dRow.Item("Profile") = ""
                dRow.Item("Subject") = "" : dRow.Item("Message") = ""
                dRow.Item("Password") = ""
                Dtbuyer.Rows.Add(dRow)
            Else
                Try
                    cboCountry.SelectedValue = Dtbuyer.Rows(0).Item("CountryCode")
                Catch ex As Exception
                End Try
                Try
                    cboIndustry.SelectedValue = Dtbuyer.Rows(0).Item("Industry")
                Catch ex As Exception
                End Try
                Try
                    cboBNature.SelectedValue = Dtbuyer.Rows(0).Item("BusinessNature")
                Catch ex As Exception
                End Try

                cboCountry.Enabled = False
                cboBNature.Enabled = False
                cboIndustry.Enabled = False
                cboEnqSource.Enabled = False
                intMode = 1

                'Admin Login Enquiry Add-----By Deepak 04 Feb 2015
                If CommonFxn.User.LoggedIn Then
                    cboEnqSource.Enabled = True
                    intMode = 4
                End If

                'Buyer Profile---------------By Deepak 15 Jan 2015
                If CommonFxn.Buyer.LoggedIn Then
                    intMode = 3
                    btnUpdate.Visible = True
                    cboCountry.Enabled = True
                    cboBNature.Enabled = True
                    cboIndustry.Enabled = True
                    cboEnqSource.Enabled = False
                End If
                'Buyer Profile---------------By Deepak 15 Jan 2015

                isCartCollection = 1
                GetItem(0)
            End If


        End Sub
#End Region
#Region "DisplayForm"

        Public Sub DisplayForm()
            'Response.Write("<table width='100%'><tr >")
            'Response.Write("")
            'Response.Write("<td align='center'>")
            'Response.Write("<table width='40%'>")
            'Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;Company Name&nbsp;</td><td style='width:50%;'>")
            'Response.Write("<input id='txtCmpName' name='txtCmpName' class='TxtBox1' style='width: 90%' runat='server' type='text' maxlength='25' />	</td></tr>")
            'Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;Company Address&nbsp;</td><td style='width:50%;'>")
            'Response.Write(" <textarea id='txtCmpAddress' name='txtCmpAddress' rows='3' cols='80' class='inputNoBorder' style='width: 89%' ></textarea></td></tr>")
            '' Response.Write("<input id='txtCmpAddress' name='txtCmpAddress' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='100' />	</td></tr>")
            'Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;Company website&nbsp;</td><td style='width:50%;'>")
            'Response.Write("<input id='txtCmpmpWebsite' name='txtCmpmpWebsite' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='50' />	</td></tr>")
            'Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;Domain&nbsp;</td><td style='width:50%;'>")
            'Response.Write("<input id='txtDomain' name='txtDomain' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='100' />	</td></tr>")
            'Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;Name&nbsp;</td><td style='width:50%;'>")
            'Response.Write("<input id='txtName' name='txtName' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='50' />	</td></tr>")
            'Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;UserID&nbsp;</td><td style='width:50%;'>")
            'Response.Write("<input id='txtUserID' name='txtUserID' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='20' onblur='ValidationUserID();' />	</td></tr>")
            'Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;Password&nbsp;</td><td style='width:50%;'>")
            'Response.Write("<input id='txtPwd' name='txtPwd' class='TxtBox1'  style='width: 90%' runat='server' type='password' maxlength='15' />	</td></tr>")
            'Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;Confirm Password&nbsp;</td><td style='width:50%;'>")
            'Response.Write("<input id='txtCnfrmPwd' name='txtCnfrmPwd' class='TxtBox1'  style='width: 90%' runat='server' type='password' maxlength='15' onblur='checkPass();' />	</td></tr>")
            'Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;Contact No.&nbsp;</td><td style='width:50%;'>")
            'Response.Write("<input id='txtContactNo' name='txtContactNo' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='15' />	</td></tr>")
            'Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;Email ID&nbsp;</td><td style='width:50%;'>")
            'Response.Write("<input id='textEmailID' name='textEmailID' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='50' onblur='EmailValidation();' />	</td></tr>")
            'Response.Write("<tr><td nowrap width='1%' align='left' class='TDTEXT'>&nbsp;Department&nbsp;</td><td style='width:50%;'>")
            'Response.Write("<input id='txtDepartment' name='txtDepartment' class='TxtBox1'  style='width: 90%' runat='server' type='text' maxlength='15' />	</td></tr>")
            'Response.Write("<tr></tr><td></td>")
            'Response.Write("</table></td></tr></table>")

        End Sub

        Public Sub DisplayActivationMsg()

            Response.Write(" <table width='100%' style='height:300px;'><tr  valign='top'><td style='width:60%;' align='left' ")
            Response.Write("<div class='msg-box'>")
            Response.Write(" <p><span style='color:#FF6600; font-weight:bold; font-size:14px;' >")
            Response.Write(" Please be informed that <br /><br />&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Your inquiry request had been successfully submitted to the email address of our site admin")
            Response.Write("Inquiry Number = " & strEnqueryHdrID & "</span><br /><br /><br /></div></td></tr></table>")
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ValidateUserID(ByVal UserID As String) As String
            Dim strQry, strValue As String
            Dim ds0 As DataSet

            strQry = " select count(pRowID) userID from tempBuyer where userid='" & UserID & " '"
            ds0 = CommonFxn.GetData(strQry)
            If ds0.Tables(0).Rows.Count < 1 Then Return ""

            strValue = ds0.Tables(0).Rows(0).Item("userID")
            Return strValue
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ValidateEmailID(ByVal sEmailID As String, ByVal IntType As Integer) As String
            Dim strQry, strValue As String
            Dim ds0 As DataSet
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If IntType = 0 Then
                strQry = " select * from Enqury where Email='" & sEmailID & "'"
            Else
                strQry = " select * from Enqury where pRowID='" & sEmailID & "'"
            End If

            ds0 = CommonFxn.GetData(strQry)
            If ds0.Tables(0).Rows.Count < 1 Then Return ""
            strValue = ds0.Tables(0).Rows(0).Item("pRowID")
            If ds0.Tables(0).Rows.Count > 0 Then
                strValue = Trim(ds0.Tables(0).Rows(0).Item("pRowID")) '0 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("FirstName")) '1 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("LastName")) '2 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("Email")) '3 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("Password")) '4 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("JobPosition")) '5 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("CompanyName")) '6 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("CountryCode")) '7 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("PhoneNo")) '8 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("State")) '9 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("City")) '10 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("Zip")) '11 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("Address")) '12 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("Industry")) '13 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("BusinessNature")) '14 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("Profile")) '15 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("Subject")) '16 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("Message")) '17 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("Status")) '18 Index
                strValue &= "|" & Val(ds0.Tables(0).Rows(0).Item("RecEnable")) '19 Index
            End If
            Return strValue
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ValidateCustomerID(ByVal sCustmoerID As String, ByVal IntType As Integer) As String
            Dim strQry, strValue As String
            Dim ds0 As DataSet
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strQry = " select ah.pRowID,IsNull(aa.Email,'') As Email,Isnull(aa.DisplayName,'') As DisplayName,Isnull(GenAssoC.Maindescr,'') As countryName," & _
                     " Isnull(aa.PhoneNo1,'') As PhoneNo1,Isnull(aa.state,'') As state,IsNull(aa.city,'') As city,IsNull(aa.zip,'') As zip ,Isnull(aa.address,'') As address " & _
                     " from AssoHeader ah " & _
                     " left join AssoAddress aa on aa.AssoID=ah.PRowID and aa.AddrType='01'  " & _
                     " left join genmst GenAssoC on GenAssoC.PGenrowID=aa.CountryID where ah.Prowid='" & sCustmoerID & "'"
            strQry &= "             " & Chr(253) & "            " & _
                      " select Ad.DeptID,genmst.MainDescr As DepartmentName from dbo.AssoDepartment Ad " & _
                      "left join genmst genmst on genmst.PGenRowID=Ad.DeptID   where Ad.AssoId='" & sCustmoerID & "' "

            ds0 = CommonFxn.GetData(strQry)
            dtHdr = ds0.Tables(0)
            If ds0.Tables(0).Rows.Count < 1 Then Return ""
            strValue = ds0.Tables(0).Rows(0).Item("pRowID")
            If ds0.Tables(0).Rows.Count > 0 Then
                strValue = Trim(ds0.Tables(0).Rows(0).Item("pRowID")) '0 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("Email")) '1 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("DisplayName")) '2 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("countryName")) '3 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("PhoneNo1")) '4 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("state")) '5 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("city")) '6 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("zip")) '7 Index
                strValue &= "|" & Trim(ds0.Tables(0).Rows(0).Item("address")) '8 Index

            End If
            Return strValue
        End Function

#End Region
        Public MRTeamID, TeamID, CompanyID, CustomerID, strDeptID As String
#Region " Save Data "
        Public Sub btnSave_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSave.ServerClick
            lblErrorMsg.Text = "" : strPassWordGenerate = ""

            MRTeamID = "" : TeamID = "" : CompanyID = "" : CustomerID = "" : strDeptID = ""
            If cboMRTeam.Items.Count > 0 Then
                MRTeamID = cboMRTeam.SelectedValue
            End If

            If cboTeam.Items.Count > 0 Then
                TeamID = cboTeam.SelectedValue
            End If
            If cboCustomer.Items.Count > 0 Then
                CustomerID = cboCustomer.SelectedValue
            End If
            strDeptID = Trim(Request("cboDept"))
            LoadData()
            Dim pOutSideCon As OutsideCon = New OutsideCon(ApplicationPAth)
            strPassWordGenerate = System.Guid.NewGuid().ToString().Substring(0, 8).ToUpper()
            ' == Save Data ==============================================================================================
            GetItem()

            If intMode = 4 Then sBuyerID = Trim(Request("hdBuyerID"))
            '================check Duplicate EmailID==========================
            If blnFromNormal Then
                If sBuyerID = "" Then
                    If Not CheckEmailIDDuplicacy() Then
                        ErrorCode2Msg("Duplicate email!!!")
                        Exit Sub
                    End If
                End If
            End If


            '================Db Tran Start==========================
            If Not pOutSideCon.ExecuteQuery("Begin Tran") Then
                ErrorCode2Msg("Could not connect to database, contact administrator!!!")
                Exit Sub
            End If

            ' -- Save Enqury HDr --------------------------------------------------
            If Not SaveEnqueryHdr(sBuyerID, strPassWordGenerate) Then
                pOutSideCon.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not save information!!")
                Exit Sub
            End If
            If Trim(Request("hdItemDtl")) <> "" Then
                ' -- Save Enqury Detail -------------------------------------
                If Not SaveCarthdr() Then
                    pOutSideCon.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not save information!!")
                    Exit Sub
                End If

                If Not SaveCartItemDtl() Then
                    pOutSideCon.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not save information!!")
                    Exit Sub
                End If

                If Not SendMail() Then
                    ErrorCode2Msg("mail sending Failed")
                End If
            End If
            'ErrorCode2Msg("Saved successfully")
            pOutSideCon.ExecuteQuery("Commit Tran")


            'Revome Session Item Entry
            HttpContext.Current.Session("ShoppingCart") = Nothing
            'Revome Session Item Entry
            LoadData()
            ' lblErrorMsg.ForeColor = Drawing.Color.Green
            ' -------------------------------------------------------------------------
            IsblnSave = True
            savebtn.Visible = False
            ' ===========================================================================================================

        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal strErr As String = "")
            lblErrorMsg.Text = Trim(strErr)
            lblErrorMsg.Visible = Trim(strErr) <> ""
        End Sub
        Private Function SaveEnqueryHdr(ByVal sBuyerID As String, ByVal sPassword As String) As Boolean
            Dim pOutSideCon As OutsideCon = New OutsideCon(ApplicationPAth)
            Dim Location As String = pOutSideCon.Location(ApplicationPAth)


            If sBuyerID <> "" And intMode = 4 Then
                strEnqueryHdrID = sBuyerID
                strBuyerID = sBuyerID
            Else

                strEnqueryHdrID = pOutSideCon.GenerateNewID("Enqury", "pRowID", Location)
                strQry = " INSERT INTO Enqury(pRowID,LocID,FirstName,LastName ,Email ,JobPosition ,CompanyName ,CountryCode,PhoneNo,State ," & _
                         " City,Zip,Address,Industry,BusinessNature,Profile ,Subject,Message,recEnable,recDt,Status,Password,MerchID,TeamID,CustomerID,DeptID,EnquryType) " & _
                     " VALUES('" & strEnqueryHdrID & "','" & Location & "','" & Trim(Request("txtFirstName")) & "','" & Trim(Request("txtlastName")) & "'," & _
                     " '" & Trim(Request("textEmailID")) & "','" & Trim(Request("txtJobPosition")) & "','" & Trim(Request("txtCmpName")) & "', " & _
                     " '" & Trim(cboCountry.SelectedValue) & "','" & Trim(Request("txtContactNo")) & "','" & Trim(Request("txtState")) & "', " & _
                     " '" & Trim(Request("txtCity")) & "','" & Trim(Request("txtZip")) & "','" & Trim(Request("txtCmpAddress")) & "', " & _
                     " '" & Trim(cboIndustry.SelectedValue) & "','" & Trim(cboBNature.SelectedValue) & "','" & Trim(Request("txtProfile")) & "', " & _
                     " '" & Trim(Request("txtSubject")) & "','" & Trim(Request("txtBody")) & "',1,getDate(),'00','" & Trim(sPassword) & "', " & _
                     " '" & IIf(Trim(MRTeamID) = "", "NULL", MRTeamID) & "','" & IIf(Trim(TeamID) = "", "NULL", TeamID) & "'," & _
                     " '" & IIf(Trim(CustomerID) = "", "Null", CustomerID) & "','" & IIf(Trim(strDeptID) = "", "NULL", strDeptID) & "','" & IIf(blnFromMaster = True, "0", "1") & "') "

                If Not pOutSideCon.ExecuteQuery(strQry) Then strEnqueryHdrID = "" : Return False
                strBuyerID = strEnqueryHdrID

            End If
            'If isAutoApproval Then
            '    If Not SendMail() Then
            '        Return False
            '    End If
            'End If

            Return True

        End Function
        Private Function SaveCarthdr() As Boolean
            Dim pOutSideCon As OutsideCon = New OutsideCon(ApplicationPAth)
            Dim Location As String = pOutSideCon.Location(ApplicationPAth)
            strCartHdrID = pOutSideCon.GenerateNewID("CartHdr", "pRowID", Location)
            strQry = " INSERT INTO CartHdr (pRowID,LocID,UserID,recDt,IsRequestSent,RequestDate, EnquirySourceID) " & _
                   " VALUES('" & strCartHdrID & "','" & Location & "','" & strEnqueryHdrID & "'," & _
                   " getDate(),0,getDate(),'" & IIf(CommonFxn.User.LoggedIn, IIf(Trim(cboEnqSource.SelectedValue) <> "", cboEnqSource.SelectedValue, "DEL0000000"), "DEL0000000") & "')"
            If Not pOutSideCon.ExecuteQuery(strQry) Then strCartHdrID = "" : Return False

            Return True
        End Function
        Private Function SaveCartItemDtl() As Boolean
            Dim intItSzLoop As Integer
            Dim strTemp, arrTemp(), arrItRow() As String

            Dim pOutSideCon As OutsideCon = New OutsideCon(ApplicationPAth)
            Dim Location As String = pOutSideCon.Location(ApplicationPAth)
            strTemp = Request("hdItemDtl")        ' jRowSep='|~!', jFldSep='!~|'
            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")
            For intItSzLoop = 0 To arrTemp.Length - 1
                arrItRow = Split(arrTemp(intItSzLoop), "!~|")
                strCartItemDtlID = pOutSideCon.GenerateNewID("CartItemDtl", "pRowID", Location)
                strQry = " INSERT INTO CartItemDtl (pRowID ,LocID ,CartHdrID ,ItemID ,Qty ,recEnable ,recDt ,ItemPrice) " & _
                     " VALUES('" & strCartItemDtlID & "','" & Location & "','" & strCartHdrID & "'," & _
                     " '" & arrItRow(0) & "',0 , 1 , getDate() ,0)"
                If Not pOutSideCon.ExecuteQuery(strQry) Then strCartItemDtlID = "" : Return False
            Next
            Return True
        End Function
#End Region

#Region "Update Profile"
        Public Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strWebPath As String


            Dim pOutSideCon As OutsideCon = New OutsideCon(ApplicationPAth)
            lblErrorMsg.Text = ""

            '================Db Tran Start==========================
            If Not pOutSideCon.ExecuteQuery("Begin Tran") Then
                ErrorCode2Msg("Could not connect to database, contact administrator!!!")
                Exit Sub
            End If

            If Not UpdateBuyerProfile(pOutSideCon) Then
                pOutSideCon.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not update profile information!!")
                Exit Sub
            End If

            If Not pOutSideCon.ExecuteQuery("Commit Tran") Then
                pOutSideCon.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not connect to database, contact administrator!!!")
                Exit Sub
            End If

            IsblnSave = False
            savebtn.Visible = False
            btnUpdate.Visible = True
            intMode = 3

            If CommonFxn.Buyer.OnProfileUpdate(strBuyerID) Then
                strWebPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)
                System.Web.HttpContext.Current.Response.Redirect(strWebPath & "/Buyer/EnquryFrm.aspx?OpenMode=3&pRowID=" & strBuyerID & "")
            End If
        End Sub
        Private Function UpdateBuyerProfile(ByRef pOutSideCon As OutsideCon) As Boolean
            Dim Location As String = pOutSideCon.Location(ApplicationPAth)

            strQry = "Update Enqury Set "
            strQry &= "FirstName='" & Trim(Request("txtFirstName")) & "',"
            strQry &= "LastName='" & Trim(Request("txtlastName")) & "',"
            strQry &= "Password='" & Trim(Request("txtPassword")) & "',"
            strQry &= "JobPosition='" & Trim(Request("txtJobPosition")) & "',"
            strQry &= "CompanyName='" & Trim(Request("txtCmpName")) & "',"
            strQry &= "CountryCode='" & Trim(cboCountry.SelectedValue) & "',"
            strQry &= "PhoneNo='" & Trim(Request("txtContactNo")) & "',"
            strQry &= "State='" & Trim(Request("txtState")) & "',"
            strQry &= "City='" & Trim(Request("txtCity")) & "',"
            strQry &= "Zip='" & Trim(Request("txtZip")) & "',"
            strQry &= "Address='" & Trim(Request("txtCmpAddress")) & "',"
            strQry &= "Industry='" & Trim(cboIndustry.SelectedValue) & "',"
            strQry &= "BusinessNature='" & Trim(cboBNature.SelectedValue) & "',"
            strQry &= "Profile='" & Trim(Request("txtProfile")) & "',"
            strQry &= "EditDt=Getdate() "

            strQry &= "Where "
            strQry &= "pRowID='" & strBuyerID & "'"

            If Not pOutSideCon.ExecuteQuery(strQry) Then strBuyerID = "" : Return False



            Return True
        End Function
#End Region


#Region "Mail Send"
        Private Function SendMail() As Boolean
            If blnFromNormal Then
                Dim pOutSideCon As OutsideCon = New OutsideCon(ApplicationPAth)
                ' Dim encrstrCmpID As String = pOutSideCon.EncrypStr("", 50)
                Dim body As String = "Inquiry Number = " & strEnqueryHdrID & ""
                body += "<br />" + DisplayMail()
                body += "<br /><br />Thanks"
                If Not pOutSideCon.SendAnEmailViaSMTPMail("Product Enqury Details", body, Trim(Request("textEmailID"))) Then
                    Return False
                End If
            End If
            Return True
        End Function

#End Region

#Region "Check Duplicacy"
        Private Function CheckUserIDDuplicacy() As Boolean
            Dim ds As DataSet = New DataSet()
            Dim pOutSideCon As OutsideCon = New OutsideCon(ApplicationPAth)

            strQry = " Select pRowId From  TempBuyer  where UserID='" & Trim(Request("txtUserID")) & "'"
            ds = pOutSideCon.GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then
                Return False
                Exit Function
            End If
            Return True
        End Function
        Private Function CheckEmailIDDuplicacy() As Boolean
            Dim ds As DataSet = New DataSet()
            Dim pOutSideCon As OutsideCon = New OutsideCon(ApplicationPAth)
            strQry = " Select pRowId From  Enqury  where ltrim(rtrim(email))='" & Trim(Request("textEmailID")) & "'"
            ds = pOutSideCon.GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then
                Return False
                Exit Function
            End If
            Return True
        End Function

#End Region

#Region "Decryption Function "
        Public Function Decryp(ByVal SrcKey As String, ByVal SrcStr As String, ByVal N As Integer) As String
            Dim Start_No As Integer, i As Integer, y As Integer, z As Integer, l As Integer
            SrcStr = Mid(SrcStr & Space(N), 1, N)
            Start_No = 0
            For i = 1 To Len(SrcKey)
                Start_No = Start_No + Asc(Mid(SrcKey, i, 1)) * i
            Next
            Start_No = Start_No Mod 255
            Decryp = ""
            Randomize(Start_No)
            For i = 1 To N
                y = Asc(Mid(SrcStr, i, 1))
                l = Int(Rnd(-1) * 123)
                z = (y + 255 - l) Mod 255
                Decryp = Decryp + Chr(z)
            Next
        End Function
#End Region
#Region "Get Cart Item"
        Private Sub GetItem(Optional ByVal fromOut As Integer = 1)
            Dim intItSzLoop As Integer
            Dim strTemp, arrTemp(), arrItRow() As String
            Dim itemIDs, str As String
            Dim pOutSideCon As OutsideCon = New OutsideCon(ApplicationPAth)
            Dim Location As String = pOutSideCon.Location(ApplicationPAth)
            strEnqueryHdrID = pOutSideCon.GenerateNewID("Enqury", "pRowID", Location)
            If intMode = 2 Then
                Dim list As New List(Of String)(CartCollection.Keys)
                For Each str In list
                    If itemIDs <> "" Then
                        itemIDs = "'" + str + "'," + itemIDs
                    Else
                        itemIDs = "'" + str + "'"
                    End If
                Next
            End If

            strTemp = Request("hdItemDtl")
            If Trim(strTemp) <> "" And itemIDs = "" Then
                arrTemp = Split(strTemp, "|~!")
                For intItSzLoop = 0 To arrTemp.Length - 1
                    arrItRow = Split(arrTemp(intItSzLoop), "!~|")
                    If itemIDs <> "" Then
                        itemIDs = "'" + arrItRow(0) + "'," + itemIDs
                    Else
                        itemIDs = "'" + arrItRow(0) + "'"
                    End If
                Next
                fromOut = 1
            End If
            strQry = " Select ItemMst.pRowID as ReturnValues,isnull(ItemMst.ImageName,'') as ImageName,Isnull(ItemMst.ItemNo,'') as Item_Code, " & _
                  " replace(left(LTRIM(RTRIM (Isnull(ItemMst.ItemDescr,''))),25),'''','') As Item_Description, " & _
                 " ItemCode = (CASE WHEN lTrim(rTrim(ISNULL(ItemMst.IntroCode,''))) <> '' THEN lTrim(rTrim(ISNULL(IntroCode,''))) " & _
                 " ELSE dbo.RemoveZero(ItemNo,2) END),ProdID, ISNULL(IntroCode,'') as IntroCode,ISNULL(ItemMst.ItemNo,'') as ItemNo, " & _
                 " Price = Cost1 + Cost2 + Cost8 + Cost9 From   ItemMst ItemMst Left Join GenMst on GenMst.pGenRowID = ItemMst.ProdID And GenID = '035'  where isnull (ItemMst.ItemDescr,'')<>''"
            If fromOut = 1 Then
                strQry &= " and ItemMst.pRowID in (" & itemIDs & ")"
            Else
                strQry &= " and ItemMst.pRowID in (select ItemId from cartItemDtl where carthdrId='" & strBuyerID & "' )"
            End If
            Try
                Dtitemdtl = pOutSideCon.GetData(strQry).Tables(0)
            Catch ex As Exception

            End Try

        End Sub
#End Region
#Region "Accoutn Activation"
        Private Function ActivateAccount() As Boolean
            Dim ds As DataSet = New DataSet()
            Dim UserID, Password As String
            Dim pOutSideCon As OutsideCon = New OutsideCon(ApplicationPAth)
            UserID = Request("UserID")
            If UserID = "" Then
                Exit Function
                Return False
            End If
            Password = pOutSideCon.DecrypStr("", Request("Password"), 50)
            strQry = " Update TempBuyer set recEnable=1 where UserID='" & UserID & "'"
            ds = pOutSideCon.GetData(strQry)
            If Not pOutSideCon.ExecuteQuery(strQry) Then
                Return False
            End If
            Return True
        End Function
#End Region

#Region "Design Mail"

        Public Function DisplayMail() As String
            Dim strItemID, strHTML, strImageFile, sImgName As String
            Dim iRow, iCol, iNoOfRow, iNoOfCol, intLoop, iPageSize, QTY As Integer

            strHTML = ""


            strHTML &= "<table border='0' width='100%' >" & vbNewLine
            iNoOfCol = 1 : iRow = 0 : iNoOfRow = 0
            iNoOfRow = iPageSize / iNoOfCol
            If iNoOfRow = 0 OrElse (iNoOfRow * iNoOfCol) < iPageSize Then iNoOfRow += 1

            For intLoop = 0 To Dtitemdtl.Rows.Count - 1
                strHTML &= "<tr>" & vbNewLine
                strHTML &= "<td valign='top'style=' width:100%;'>" & vbNewLine
                sImgName = Trim(Dtitemdtl.Rows(intLoop).Item("ImageName"))
                If sImgName <> "" Then
                    strImageFile = "../images/CartView/" & sImgName
                Else
                    strImageFile = "../sysImages/NoImgIcon.png"
                End If

                strHTML &= "<div id='dvItemContainer_'" & intLoop & " name='dvItemContainer_'" & intLoop & " align='center' style='vertical-align:middle; border-radius: 0.50em; background-color:#fff; height:80px; " & IIf(iCol = 0, " float:left; ", "") & " display:inline-block; margin:4px 8px 4px 8px; padding:8px; border:1px solid #bbb; width:369px;'>" & vbNewLine

                strItemID = Trim(Dtitemdtl.Rows(intLoop).Item("ReturnValues"))
                strHTML &= "<table cellspacing='0' cellpadding='0' border='0' width='100%'>" & vbNewLine

                '--- Show Image ---------------------------------------------------
                strHTML &= "<tr>" & vbNewLine
                strHTML &= "<td align='Center' valign='middle' width='110px' style='border-right:1px solid #ddd; left:0px; padding:0; padding-right:8px;' Rowspan='4'>" & vbNewLine
                strHTML &= "  <div class='CartItemImg'>  <img id='imgItem_" & intLoop & "' name ='imgItem_" & intLoop & "' src='" & strImageFile & "' onclick=javascript:ShowItemMaster('" & strItemID & "'); style='cursor: pointer' alt='View Item' /> </div>" & vbNewLine
                'strHTML &= "    <input type='hidden' id='hdImageName_" & intLoop & "' name='hdImageName_" & intLoop & "' value ='" & FrontObject.FixJSText(Trim(dt_ItemDtl.Rows(intLoop).Item("ImageName"))) & "' /> "
                strHTML &= "</td>" & vbNewLine
                ' -----------------------------------------------------------------

                '--- Show Item Details --------------------------------------------
                strHTML &= "<td align='Left' valign='Center' style='padding-left:8px;' >"

                ' Item Code
                strHTML &= "<span  style='color:#666; display:inline-block; margin:2px 0 2px 0;font-size: 11px'>Item Code : </span>"
                strHTML &= "<input type='text' id='txtItemCode_" & intLoop & "' name='txtItemCode_" & intLoop & "' " & _
                                " value ='" & FrontObject.FixJSText(Trim(Dtitemdtl.Rows(intLoop).Item("ItemCode"))) & "'  readOnly " & _
                                "  style=' color:#888; width:90px;font-size: 11px;font-weight: bold' /> </br>" & vbNewLine
                strHTML &= "    <input type='hidden' id='hdItemID_" & intLoop & "' name='hdItemID_" & intLoop & "' value ='" & FrontObject.FixJSText(Trim(Dtitemdtl.Rows(intLoop).Item("ReturnValues"))) & "'/></td></tr> "

                ' Item Descr
                strHTML &= "<tr>"
                strHTML &= "<td align='Left' valign='Center' style='padding-left:8px;' >"
                strHTML &= "<span  style='color:#0582b6; margin:6px 0 0 0;font-size: 11px;font-weight: bold'>" & FrontObject.FixJSText(Trim(Dtitemdtl.Rows(intLoop).Item("Item_Description"))) & "</span></td></tr>"

                ' Price
                strHTML &= "<tr>"
                strHTML &= "<td align='Left' valign='Center' style='padding-left:8px;' >"
                strHTML &= "<span  style='color:#666; margin:6px 0 0 0; font-size: 11px'>Price :</span>&nbsp;"
                strHTML &= "<span style='color:orange; line-height:16px; font-weight:bold;'>" & Format(Dtitemdtl.Rows(intLoop).Item("Price"), "##.####") & "</span></td></tr>"

                QTY = Val(Trim(Dtitemdtl.Rows(intLoop).Item("ReturnValues")))

                ' Qty
                strHTML &= "<tr>"
                strHTML &= "<td align='Left' valign='Center' style='padding-left:8px;' >"
                strHTML &= "<span  style='color:#666; margin:2px 0 0 0;font-size: 11px'>Qty&nbsp;&nbsp; : </span>"
                strHTML &= "<input type='text' id='txtQty_" & intLoop & "' name='txtQty_" & intLoop & "' onchange=javascript:jsSetQty('hdQty_" & intLoop & "',this);" & _
                                " value = '" & QTY & "'" & _
                                "  style='font-size: 11px; color:#666; padding:2px;border-radius: 0.30em; border:1px solid #ddd; width:50px; cursor:text;' readOnly />" & vbNewLine
                strHTML &= "<input type='hidden' id='hdQty_" & intLoop & "' name='hdQty_" & intLoop & "' value='" & Request("hdQty_" & intLoop) & "' />" & vbNewLine

                strHTML &= "</td></tr>" & vbNewLine

                ' Delete Button
                'strHTML &= "<td valign='top'>" & vbNewLine
                'strHTML &= "    <img id='imgDel_" & intLoop & "' name ='imgDel_" & intLoop & "' title='Remove from Cart' src='../../sysImages/close.png' onclick=javascript:jsRemoveFromCart('hdItemID_" & intLoop & "',this); style='cursor: pointer' alt='View Item' /> " & vbNewLine
                'strHTML &= "</td>" & vbNewLine
                strHTML &= "</tr>" & vbNewLine
                ' -----------------------------------------------------------------

                strHTML &= "</table>" & vbNewLine


                ' -----------------------------------------------------------------
                strHTML &= "</div>" & vbNewLine

                'intLoop += 1 : iCol += 1


                iRow += 1
                strHTML &= "</td>"
                strHTML &= "</tr>"
            Next

            strHTML &= "</table>" & vbNewLine
            Return strHTML
        End Function

#End Region
#Region " Client Side Script "
        Protected Function BuildClientSideScript_ProductAddItem() As String

            Dim strSomeScript As String
            strSomeScript = ""
            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "ProductAddItem_setVars( 0, 0,'212','12','123');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Items ------------------------------------------------------------------------

            'If IsNothing(dtItem) Then Return ""
            'Dim intCount1 As Integer

            'strSomeScript &= "ProductAddItem_addItem('DEL0000598' , 'Printed pillowcase set',  'Printed pillowcase set', 1 );ProductAddItem_addItem('DEL0004947' , 'Printed pillowcase set',  'Printed pillowcase set', 2 );"
            If Dtitemdtl.Rows.Count > 0 Then
                For intCount1 = 0 To Dtitemdtl.Rows.Count - 1
                    Dim str As String = Replace(Trim(Dtitemdtl.Rows(intCount1).Item("Item_Description").ToString()), "'", "&#039;")
                    strSomeScript &= "ProductAddItem_addItem('" & Dtitemdtl.Rows(intCount1).Item("ReturnValues") & "' , "
                    strSomeScript &= "'" & FrontObject.FixJSText(Trim(Dtitemdtl.Rows(intCount1).Item("Item_Description"))) & "', "
                    strSomeScript &= "'" & FrontObject.FixJSText(Trim(Dtitemdtl.Rows(intCount1).Item("Item_Description"))) & "', "
                    strSomeScript &= " " & intCount1 + 1 & " );"
                Next
            End If
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ProductAddItem_SetIndex(ProductAddItem_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript

        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ProductCatalog,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------
            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "../Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "../Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "../Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("HomePageJS", "../Scripts/HomePageJS.js")
            Page.ClientScript.RegisterClientScriptInclude("DropdownContentJS", "../Scripts/dropdowncontent.js")
            ' ----------------------------------------------------------------------


            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'>  " & vbNewLine)
            '' -------------------------http://localhost:6621/BuyerEaseV2/Buyer/Script/--------------------------------------------- 
            '' ------Product  Add Item -----------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductAddItem", "../Buyer/Scripts/ProductAddItem.js")


            sbScript.Append(BuildClientSideScript_ProductAddItem())
            '' ----------------------------------------------------------------------

            '-----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region


    End Class
End Namespace
