Namespace BuyerEaseBH

    Partial Class SmplAddEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public dtMR As DataTable
        Public dtCust As DataTable
        Public dr() As DataRow

        Public strOptionID, strpRowID, strSrcSRID, strItemID, strSrcItemID, strSrcProdID, strSrcVendorID, strQry, strPOTypeID, strPOTypes As String
        Public strMRTeamID, strTeamHdrID, strCustomerID, strDeptID, strVendorID, strVendorName, _
            strProdID, strProdName, strItemRef, strItemDescr, strColorID, strColorDescr, strCustomerName, strItemRefCaption As String
        Public intDtFormat, intmode, intCloseMe, intIsColor, intIsSize, intSku, intVendorHelp, intProductHelp As Integer
        Public canVendorGenerate, blnShowCustomer, blnShowVendor, IsAbbrv As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(SmplAddEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strSrcSRID = Trim(Request("SrcSRID"))           ' Copy From an Existing Sample Request
            strItemID = Trim(Request("ItemID"))
            intmode = Val(Request("Mode"))
            strPOTypes = Trim(Request("POTypes"))
            strPOTypeID = Trim(Request("POType"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            intmode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 2, 0)
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~16")) = 2 Then
                strItemRefCaption = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~18")
            ElseIf Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~16")) = 1 Then
                strItemRefCaption = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17")
            Else : strItemRefCaption = "Item Ref"
            End If
            IsAbbrv = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~55")) > 0

            intSku = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~13")) ''Added By Niraj For Sku no 27 May 2015
            intVendorHelp = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~15")) ''Added By Niraj For Vendor AutoComplete 27 May 2015
            intProductHelp = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~16")) ''Added By Niraj For Product Auto Complete 27 May 2015

            'If CommonFxn.User.ContactType > 0 Then
            '    Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            '    Exit Sub
            'End If

            If Trim(strItemID) <> "" Then
                LoadStyleData()
            ElseIf Trim(strSrcSRID) <> "" Then
                LoadSourceSRData()
            End If

            If Not IsPostBack Then
                If CommonFxn.User.ContactType = 0 Then
                    LoadMRTeam()
                    cboMRTeam_TextChanged(sender, e)
                    FrontObject.FillGenDef(cboSizeString, "025")
                End If
                If CommonFxn.User.ContactType = 2 Then
                    LoadVendorsCustomersData(CommonFxn.User.ContactID)
                End If
                If CommonFxn.User.ContactType = 1 Then
                    LoadCustomerDepts(CommonFxn.User.ContactID)
                End If
            End If
            If CommonFxn.User.ContactType = 2 Then
                strVendorName = CommonFxn.User.ContactName
                strVendorID = CommonFxn.User.ContactID
            ElseIf CommonFxn.User.ContactType = 1 Then
                strCustomerName = CommonFxn.User.ContactName
                strCustomerID = CommonFxn.User.ContactID
            End If

            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40

            btnSubmit.Attributes.Add("onclick", "return CallSubmitButton()")
            Me.Title = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & "Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Sub LoadStyleData()
            Dim strQry As String
            strQry = " Select itm.ItemNo, itm.ItemDescr, itm.IntroCode, " & _
                " ISNull(itm.ProdID, '') As ProdID, ISNULL(gdProd.MainDescr,'') As ProdDescr, " & _
                " gdProd.numVal2 as IsColor " & _
                " From ItemMst itm " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
                " Where itm.pRowID = '" & Trim(strItemID) & "' "
            DataSet = CommonFxn.GetData(strQry)
            strItemDescr = "" : strItemRef = "" : strProdID = "" : strProdName = "" : intIsColor = 0
            If DataSet.Tables(0).Rows.Count > 0 Then
                strItemDescr = DataSet.Tables(0).Rows(0).Item("ItemDescr")
                If Trim(DataSet.Tables(0).Rows(0).Item("IntroCode")) <> "" Then
                    strItemRef = DataSet.Tables(0).Rows(0).Item("IntroCode")
                Else
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItemRef = Trim(DataSet.Tables(0).Rows(0).Item("ItemNo"))
                    Else
                        strItemRef = FrontObject.removeZeros(DataSet.Tables(0).Rows(0).Item("ItemNo"), 2)
                    End If
                End If
                strProdID = DataSet.Tables(0).Rows(0).Item("ProdID")
                strProdName = DataSet.Tables(0).Rows(0).Item("ProdDescr")
                intIsColor = DataSet.Tables(0).Rows(0).Item("IsColor")
            End If
        End Sub
        Private Sub LoadSourceSRData()
            Dim strQry As String
            strQry = " Select ISNULL(SmplR.MRTeam, '') As MRTeam, ISNULL(SmplR.TeamID, '') As TeamID, " & _
                " ISNULL(SmplR.CustomerID, '') As CustomerID, ISNULL(SmplR.CustDeptID, '') As DeptID, " & _
                " ISNULL(SmplR.VendorID, '') As VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(Ven.Abbrv,'') as VendorAbbrv," & _
                " SmplR.ItemID, SmplR.CustRefNo, SmplR.ItemDescr As SItemDescr, itm.ItemNo, itm.ItemDescr, " & _
                " ISNull(itm.ProdID, '') As ProdID, ISNULL(gdProd.MainDescr,'') As ProdDescr, gdProd.numVal2 as IsColor, " & _
                " ISNULL(SmplR.ColorID,'') As ColorID, ISNULL(GenColor.MainDescr,'') As ColorDescr " & _
                " From SampleRqstHdr SmplR" & _
                " Inner Join ItemMst itm On itm.pRowID = SmplR.ItemID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = SmplR.VendorID " & _
                " Left Join GenMst gdProd On gdProd.pGenRowID = itm.ProdID " & _
                " Left Join GenMst GenColor On GenColor.pGenRowID = SmplR.ColorID " & _
                " Where SmplR.pRowID = '" & Trim(strSrcSRID) & "'"

            DataSet = CommonFxn.GetData(strQry)

            strMRTeamID = "" : strTeamHdrID = "" : strCustomerID = "" : strDeptID = "" : strVendorID = "" : strVendorName = ""
            strItemDescr = "" : strItemRef = "" : strProdID = "" : strProdName = "" : intIsColor = 0
            strColorID = "" : strColorDescr = ""
            If DataSet.Tables(0).Rows.Count > 0 Then
                strMRTeamID = DataSet.Tables(0).Rows(0).Item("MRTeam")
                strTeamHdrID = DataSet.Tables(0).Rows(0).Item("TeamID")

                strCustomerID = DataSet.Tables(0).Rows(0).Item("CustomerID")
                strDeptID = DataSet.Tables(0).Rows(0).Item("DeptID")

                strVendorID = DataSet.Tables(0).Rows(0).Item("VendorID")
                strVendorName = Replace(IIf(IsAbbrv AndAlso Trim(DataSet.Tables(0).Rows(0).Item("VendorAbbrv")) <> "", Trim(DataSet.Tables(0).Rows(0).Item("VendorAbbrv")), Trim(DataSet.Tables(0).Rows(0).Item("Vendor"))), "'", "&#39;")

                strProdID = DataSet.Tables(0).Rows(0).Item("ProdID")
                strProdName = DataSet.Tables(0).Rows(0).Item("ProdDescr")
                intIsColor = DataSet.Tables(0).Rows(0).Item("IsColor")

                strItemID = DataSet.Tables(0).Rows(0).Item("ItemID")
                If Trim(DataSet.Tables(0).Rows(0).Item("SItemDescr")) <> "" Then
                    strItemDescr = DataSet.Tables(0).Rows(0).Item("SItemDescr")
                Else
                    strItemDescr = DataSet.Tables(0).Rows(0).Item("ItemDescr")
                End If

                If Trim(DataSet.Tables(0).Rows(0).Item("CustRefNo")) <> "" Then
                    strItemRef = DataSet.Tables(0).Rows(0).Item("CustRefNo")
                Else
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItemRef = Trim(DataSet.Tables(0).Rows(0).Item("ItemNo"))
                    Else
                        strItemRef = FrontObject.removeZeros(DataSet.Tables(0).Rows(0).Item("ItemNo"), 2)
                    End If
                End If

                strColorID = DataSet.Tables(0).Rows(0).Item("ColorID")
                strColorDescr = DataSet.Tables(0).Rows(0).Item("ColorDescr")

                strSrcItemID = strItemID
                strSrcProdID = strProdID
                strSrcVendorID = strVendorID
            End If
        End Sub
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
                FrontObject.FindDropDown(cboMRTeam, strMRTeamID)
            End If
            cboMRTeam.Enabled = cboMRTeam.Items.Count > 1 And Trim(strSrcSRID) = ""
        End Sub
        Protected Sub cboMRTeam_TextChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboMRTeam.TextChanged

            Dim strQry As String

            If cboMRTeam.SelectedValue = "" Then
                ErrorCode2Msg("User '" & CommonFxn.User.Name & "' is not associated with any M R Team.")
                Exit Sub
            End If

            ' -- Load Team ----------------------------------------------------------
            strQry = "Select th.pRowID as TeamID, th.TeamDescr " & _
                " From TeamDtl td " & _
                " Inner Join TeamHdr th on th.pRowID = td.TeamHdrID " & _
                " Where td.UserType = '01' And td.SubTeamID = '" & Trim(cboMRTeam.SelectedValue) & "' " & _
                " Order by TeamDescr "
            ' -----------------------------------------------------------------------
            ' -- Load Customer & Departments ----------------------------------------
            'strQry &= "         " & Chr(253) & "        " & _
            '    " Select DISTINCT ah.pRowID as CustomerID, ah.DisplayName as CustomerName, " & _
            '    " ISNULL(gdDept.MainDescr,'') As DeptDescr, ISNULL(ad.pRowID,'') As DeptID " & _
            '    " From TeamAssociate ta " & _
            '    " Inner Join AssoHeader ah on ah.AssociateTypeID = ta.AssoMainID And ah.pRowID = ta.AssoID " & _
            '    " Left Join AssoDepartment ad on ad.AssoMainID = ta.AssoMainID And ad.AssoID = ta.AssoID and (ta.DeptID is null Or (ta.DeptID is not null And ad.pRowID = ta.DeptID)) " & _
            '    " Left Join GenMst gdDept on gdDept.GenID = '315' And gdDept.pGenRowID = ad.DeptID " & _
            '    " Where ta.AssoMainID = '01' And ta.SubTeamID = '" & Trim(cboMRTeam.SelectedValue) & "' " & _
            '    " Order by ah.DisplayName,ah.pRowID,ISNULL(gdDept.MainDescr,''),ISNULL(ad.pRowID,'') "
            strQry &= "         " & Chr(253) & "        " & _
                " SELECT DISTINCT ah.pRowID as CustomerID, " & _
                IIf(IsAbbrv, "CASE WHEN ISNULL(ah.Abbrv, '') = '' THEN ISNULL(ah.DisplayName, '') ELSE ISNULL(ah.Abbrv, '') END ", " ah.DisplayName ") & " as CustomerName, " & _
                " ISNULL(gdDept.MainDescr,'') As DeptDescr, ISNULL(ad.pRowID,'') As DeptID " & _
                " From AssoHeader ah " & _
                " Left Join AssoDepartment ad on ad.AssoMainID = ah.AssociateTypeID And ad.AssoID = ah.pRowID " & _
                " Left Join GenMst gdDept on gdDept.GenID = '315' And gdDept.pGenRowID = ad.DeptID " & _
                " Where ah.AssociateTypeID = '01' and ah.recenable=1 " 'here receNABLE added by Vivek for ACbrother request on 02 "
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
            FrontObject.FindDropDown(cboTeam, strTeamHdrID)
            cboTeam.Enabled = cboTeam.Items.Count > 1 And Trim(strSrcSRID) = ""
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
            FrontObject.FindDropDown(cboCustomer, strCustomerID)
            cboCustomer.Enabled = cboCustomer.Items.Count > 1 And Trim(strSrcSRID) = ""
            ' -----------------------------------------------------------------------
            If cboTeam.Items.Count < 1 Or cboCustomer.Items.Count < 1 Then
                strQry = "M R Team '" & cboMRTeam.SelectedItem.Text & "' is not associated with any "
                If cboTeam.Items.Count < 1 Then strQry &= "Team"
                If cboTeam.Items.Count < 1 And cboCustomer.Items.Count < 1 Then strQry &= " or "
                If cboCustomer.Items.Count < 1 Then strQry &= " Customer "
                ErrorCode2Msg(strQry)
            Else
                ErrorCode2Msg()
            End If
        End Sub

        Public Sub LoadVendorsCustomersData(ByVal vendorId As String)
            Dim strQry As String


            strQry = "Select AH.pRowID as CustomerID, " & _
            " Case AH.DisplayName When '' Then AH.Name Else AH.DisplayName End as CustomerName, " & _
                    " ISNULL(gdDept.MainDescr,'') As DeptDescr, ISNULL(ad.pRowID,'') As DeptID " & _
                    " From AssoHeader AH  " & _
                     " Left Join AssoDepartment ad on ad.AssoID = Ah.Prowid   " & _
                      " Left Join GenMst gdDept on gdDept.GenID = '315' And gdDept.pGenRowID = ad.DeptID and ad.prowid in (" & _
                    " Select distinct pohdr.deptid from pohdr  where customerId=ah.prowid  union  select distinct custdeptid from SampleRqstHdr  where CustomerId=ah.prowid) " & _
                    " Where AH.pRowID in  " & _
                    "   (                 " & _
                    "       Select Distinct CustomerID " & _
                    "       From  POhdr where Pohdr.VendorId='" & Trim(vendorId) & "' " & _
                    "           UNION                           " & _
                    "       Select Distinct CustomerId  " & _
                    "       From SampleRqstHdr where  vendorId='" & Trim(vendorId) & "' " & _
                    "     )              " & _
                    "    Order by  Case AH.DisplayName When '' Then  AH.Name Else AH.DisplayName End "
            ' -----------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtCust = DataSet.Tables(0)
            Dim intLoop As Integer
            If cboCustomer_2.Items.Count = 0 Then
                ' --- Fill Customer Combo -----------------------------------------------

                intLoop = 0
                cboCustomer_2.Items.Clear()
                While intLoop < dtCust.Rows.Count
                    strQry = dtCust.Rows(intLoop).Item(1)
                    FrontObject.Add2DropDown(cboCustomer_2, dtCust.Rows(intLoop).Item(1), dtCust.Rows(intLoop).Item(0))
                    Do While intLoop < dtCust.Rows.Count
                        If strQry <> dtCust.Rows(intLoop).Item(1) Then Exit Do
                        intLoop += 1
                    Loop
                End While
                FrontObject.FindDropDown(cboCustomer_2, strCustomerID)
                cboCustomer_2.Enabled = cboCustomer_2.Items.Count > 1
            End If
            Dim selectedcustomer As String
            Dim dr As DataRow()

            selectedcustomer = cboCustomer_2.SelectedValue

            dr = dtCust.Select("CustomerID='" & selectedcustomer & "'")
            For intLoop = 0 To dr.Length - 1
                FrontObject.Add2DropDown(cboDept_2, dr(intLoop).Item(2), dr(intLoop).Item(3))

            Next
        End Sub

        Public Sub LoadCustomerDepts(ByVal customerId As String)
            Dim strQry As String
            Dim strToReturn As String = ""
            strQry = "Select  ISNULL(ad.pRowID,'') As DeptID,  ISNULL(gdDept.MainDescr,'') As DeptDescr" & _
                    "  From AssoHeader AH   " & _
                    " Left Join AssoDepartment ad on ad.AssoID = Ah.Prowid    " & _
                    " Left Join GenMst gdDept on gdDept.GenID = '315' And gdDept.pGenRowID = ad.DeptID " & _
                    " where Ah.Prowid='" & customerId & "' Order by  Case AH.DisplayName When '' Then  AH.Name Else AH.DisplayName End "
            ' -----------------------------------------------------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            DataSet = CommonFxn.GetData(strQry)
            dtCust = DataSet.Tables(0)

            FrontObject.FillDropDown(cboDept_1, DataSet.Tables(0))

        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function LoadVendorsCustomersDepts(ByVal customerId As String) As String
            Dim strQry As String
            Dim strToReturn As String = ""

            strQry = "Select AH.pRowID as CustomerID,  Case AH.DisplayName When '' Then AH.Name Else AH.DisplayName End as CustomerName,  " & _
                     " ISNULL(gdDept.MainDescr,'') As DeptDescr, ISNULL(ad.pRowID,'') As DeptID  " & _
                    "  From AssoHeader AH   " & _
                    " Left Join AssoDepartment ad on ad.AssoID = Ah.Prowid    " & _
                    " Left Join GenMst gdDept on gdDept.GenID = '315' And gdDept.pGenRowID = ad.DeptID " & _
                    " where Ah.Prowid='" & customerId & "' and ad.prowid in (" & _
                    " Select distinct deptId from pohdr where customerid='" & customerId & "'" & _
                    "             union " & _
                    " select distinct custdeptid from sampleRqsthdr where customerid='" & customerId & "'" & _
                    ")Order by  Case AH.DisplayName When '' Then  AH.Name Else AH.DisplayName End "
            ' -----------------------------------------------------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            DataSet = CommonFxn.GetData(strQry)
            dtCust = DataSet.Tables(0)
            Dim intloop As Integer
            For intloop = 0 To dtCust.Rows.Count - 1
                strToReturn &= "!" & dtCust.Rows(intloop).Item(2) & "^" & dtCust.Rows(intloop).Item(3)
            Next
            Return strToReturn

        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function LoadCustomersMRData(ByVal selectedCustomer As String, ByVal selectedDept As String) As String
            Dim strQry As String
            Dim strToReturn As String = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            If CommonFxn.User.ContactType = 2 Then
                strQry = " Select distinct th.pRowID As MRTeamID, um.UserName As MRTeamDescr " & _
                  " From SubTeamDtl td " & _
                  " Inner Join SubTeamHdr th on th.pRowID = td.SubTeamHdrID and th.recEnable = 1 " & _
                  " Inner Join UserMaster um on um.pUserID = th.HeadUserID " & _
                  " Where th.UserType = '01' And th.pRowID in (Select distinct mrteam from (" & _
                    " SELECT distinct MRTeam FROM SAMPLERQSTHDR where customerid='" & selectedCustomer & "'  " & _
                    " " & IIf(selectedDept <> "", " and CustDeptId='" & selectedDept & "' ", "") & " " & _
                    "             union " & _
                    " select distinct MRTeam from pohdr where customerid='" & selectedCustomer & "' " & _
                    " " & IIf(selectedDept <> "", " and DeptId='" & selectedDept & "' ", "") & " " & _
                    " ) as a" & _
                    " ) and td.recEnable = 1 " & _
                  " Order by MRTeamDescr "
            Else
                strQry = "  Select distinct th.pRowID As MRTeamID, um.UserName As MRTeamDescr " & _
              "  From SubTeamDtl td " & _
              " Inner Join SubTeamHdr th on th.pRowID = td.SubTeamHdrID and th.recEnable = 1 " & _
              " Inner Join UserMaster um on um.pUserID = th.HeadUserID " & _
              " Where th.UserType = '01' And th.pRowID in (select subteamid from TeamAssociate where assoid='" & selectedCustomer & "' and isnull(deptid,'')='" & selectedDept & " ') " & _
               "  and td.recEnable = 1 " & _
              " Order by MRTeamDescr "

            End If

            DataSet = CommonFxn.GetData(strQry)
            dtMR = DataSet.Tables(0)
            Dim intloop As Integer
            For intloop = 0 To dtMR.Rows.Count - 1
                strToReturn &= "!" & dtMR.Rows(intloop).Item(1) & "^" & dtMR.Rows(intloop).Item(0)
            Next
            Return strToReturn
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function LoadVendorsForCustomersDepts(ByVal selectedDept As String) As String
            Dim strQry As String
            Dim strToReturn As String = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            strQry = " Select AH.pRowID as CustomerID,  Case AH.DisplayName When '' Then AH.Name Else AH.DisplayName End as VendorName" & _
                        " From AssoHeader AH  " & _
                        " Where AH.pRowID in  " & _
                        " (Select Distinct VendorId  " & _
                        " From  POhdr where Pohdr.CustomerId='" & CommonFxn.User.ContactID & "' " & _
                        " UNION " & _
                        " Select Distinct VendorId " & _
                        " From SampleRqstHdr where  CustomerId ='" & CommonFxn.User.ContactID & "' ) " & _
                        " Order by  Case AH.DisplayName When '' Then  AH.Name Else AH.DisplayName End "

            DataSet = CommonFxn.GetData(strQry)
            dtMR = DataSet.Tables(0)
            Dim intloop As Integer
            For intloop = 0 To dtMR.Rows.Count - 1
                strToReturn &= "!" & dtMR.Rows(intloop).Item(1) & "^" & dtMR.Rows(intloop).Item(0)
            Next
            Return strToReturn
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function LoadMRsTeamData(ByVal selectedMR As String) As String
            Dim strQry As String
            Dim strToReturn As String = ""
            strQry = "Select th.pRowID as TeamID, th.TeamDescr " & _
                " From TeamDtl td " & _
                " Inner Join TeamHdr th on th.pRowID = td.TeamHdrID " & _
                " Where td.UserType = '01' And td.SubTeamID = '" & selectedMR & "' " & _
                " Order by TeamDescr "
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            DataSet = CommonFxn.GetData(strQry)
            Dim dtMRteam As New DataTable
            dtMRteam = DataSet.Tables(0)
            Dim intloop As Integer
            For intloop = 0 To dtMRteam.Rows.Count - 1
                strToReturn &= "!" & dtMRteam.Rows(intloop).Item(1) & "^" & dtMRteam.Rows(intloop).Item(0)
            Next
            Return strToReturn

        End Function

#End Region

#Region " Get Item Details "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetItemDetails(ByVal strItemCode As String, Optional ByVal intCodeType As Int16 = 0) As String
            Dim strQry, strItemString As String
            Dim dsItem As DataSet

            strQry = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strItemCode) = "" Then Return ""

            '-- Load Item----------------------------------------
            strQry = " Select gdProd.pGenRowID As ProdID, gdProd.MainDescr As ProdDescr, " & _
                " gdProd.NumVal2 as IsColor, gdProd.NumVal3 as IsSize, " & _
                " itm.pRowID As ItemID, itm.ItemNo, itm.IntroCode As ItemRef, itm.ItemDescr " & _
                " From Itemmst itm " & _
                " Left Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID And gdProd.GenID = '035' " & _
                " Where 1=1 "
            If intCodeType > 0 Then
                strQry &= " And (itm.IntroCode = '" & Replace(strItemCode, "'", "''") & "'   " & _
                    " Or itm.IntroCode2 = '" & Replace(strItemCode, "'", "''") & "'   " & _
                    " Or itm.ItemBriefDescr = '" & Replace(strItemCode, "'", "''") & "'   " & _
                    " Or itm.ItemNo = '" & Replace(strItemCode, "'", "''") & "' " & _
                    " Or itm.ItemNo = '" & Replace(FrontObject.PadZeros(strItemCode, 2), "'", "''") & "' " & _
                    " ) "
            Else
                strQry &= " And (itm.pRowID = '" & Replace(strItemCode, "'", "''") & "') "
            End If
            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            If Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) <> "" _
                    And Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) = Trim(strItemCode) Then
                strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemRef"))
            Else
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemNo"))
                Else
                    strItemString = FrontObject.removeZeros(dsItem.Tables(0).Rows(0).Item("ItemNo"), 2)
                End If
            End If
            strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemID")) _
                & "|" & strItemString _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ItemDescr")) _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ProdID")) _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ProdDescr")) _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsColor"), "0") _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsSize"), "0")

            Return strItemString
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetColorID(ByVal strColorDescr As String) As String
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            GetColorID = FrontObject.MapGenDef("010", strColorDescr)
        End Function
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick, btnSubmit_2.ServerClick, btnSubmit_1.ServerClick

            ' --- Get Form Values -------------------------------------------------

            Dim btnsave As System.Web.UI.HtmlControls.HtmlInputSubmit = DirectCast(sender, System.Web.UI.HtmlControls.HtmlInputSubmit)

            strMRTeamID = IIf(btnsave.ID = "btnSubmit", cboMRTeam.SelectedValue, IIf(btnsave.ID = "btnSubmit_2", Request("cboMRTeam_2"), Request("cboMR_1")))
            strTeamHdrID = IIf(btnsave.ID = "btnSubmit", cboTeam.SelectedValue, IIf(btnsave.ID = "btnSubmit_2", Request("cboTeam_2"), Request("cboMRTeam_1")))

            strCustomerID = IIf(btnsave.ID = "btnSubmit", cboCustomer.SelectedValue, IIf(btnsave.ID = "btnSubmit_2", cboCustomer_2.SelectedValue, Trim(Request("hdCustomerID"))))

            strDeptID = IIf(btnsave.ID = "btnSubmit", Trim(Request("cboDept")), IIf(btnsave.ID = "btnSubmit_2", Trim(Request("cboDept_2")), Trim(Request("cboDept_1"))))

            strVendorID = IIf(btnsave.ID = "btnSubmit_1", Trim(Request("cboVendor_1")), Trim(Request("hdVendorID")))
            strVendorName = Trim(Request("hdVendor"))

            strProdID = Trim(Request("hdProductID"))
            strProdName = Trim(Request("hdProduct"))
            intIsColor = Val(Request("hdItemColor"))
            intIsSize = Val(Request("hdItemSize"))

            strItemID = Trim(Request("hdItemID"))
            strItemRef = Trim(Request("hdItemRef"))
            strItemDescr = Trim(Request("txtItemDescr"))

            strColorID = Trim(Request("hdColorID"))
            strColorDescr = Trim(Request("txtColor"))
            ' ---------------------------------------------------------------------

            ' --- Generate Masters ------------------------------------------------
            If Trim(strItemID) = "" Then
                If Not SaveItemMaster() Then Exit Sub
            End If
            If intIsColor > 0 And Trim(strColorID) = "" Then
                If Not FrontObject.SaveGenDef("010", "Color", strColorDescr, strColorID) Then Exit Sub
            End If
            ' ---------------------------------------------------------------------

            '-------- Server Side Validation For Check the Exist Sample Request  for Same Customer, Vndor, SKUNO----------------------------------
            strQry = " Select IsNull(Max(pRowID),'') as pRowID From SampleRqstHdr " & _
                 " Where CustomerID = '" & Trim(strCustomerID) & "' " & _
                 "      And VendorID = '" & Trim(strVendorID) & "' " & _
                 "      And ItemID = '" & Trim(strItemID) & "' " & _
                 "      And ColorID " & IIf(Trim(strColorID) = "", " is null ", " = '" & Trim(strColorID) & "' ") & " "
            DataSet = CommonFxn.GetData(strQry)

            If DataSet.Tables(0).Rows.Count > 0 Then
                strpRowID = Trim(DataSet.Tables(0).Rows(0).Item("pRowID"))
                If Trim(strpRowID) <> "" Then
                    intCloseMe = 1
                    Exit Sub
                End If
            End If
            ' ---------------------------------------------------------------------------------------------------------------------------------------
            If Trim(strSrcSRID) = "" Then
                If Not GenerateNewSR(strDeptID) Then Exit Sub
            Else
                If Not CopySR() Then Exit Sub
            End If
            ' ---------------------------------------------------------------------------------------------------------------------------------------
            ErrorCode2Msg("")
            intCloseMe = 1
        End Sub
        Private Function SaveItemMaster() As Boolean
            Dim strNewItemID, strItemNo, strProdAbbrv, strSizeID, strUnitId, strTnAID As String

            strTnAID = POFxn.GetDefaultTnAID()

            ' --- If User has rights ----------------------------------------------
            If Not CommonFxn.GetOption("301061001") Then Return False
            ' ---------------------------------------------------------------------

            ' -- Server side validations ------------------------------------------
            ' Not Blank
            If Trim(strItemDescr) = "" Then
                ErrorCode2Msg("Item Description cannot be blank!")
                Return False
            End If

            ' Unique
            strQry = " Select pRowID From ItemMst " & _
                " Where pRowID <> '" & strItemID & "' " & _
                " And IntroCode = '" & Replace(Trim(strItemRef), "'", "''") & "' " & _
                " And ItemDescr = '" & Replace(Trim(strItemDescr), "'", "''") & "' "
            DataSet = CommonFxn.GetData(strQry)

            If DataSet.Tables(0).Rows.Count > 0 Then
                strItemID = DataSet.Tables(0).Rows(0).Item("pRowID")
                Return True
            End If

            ' Size Group
            strSizeID = ""
            If intIsSize > 0 Then
                strSizeID = Trim(cboSizeString.SelectedValue)
                If Trim(strSizeID) = "" Then
                    ErrorCode2Msg("Size Group is not defined!")
                    Return False
                End If
            End If
            ' ---------------------------------------------------------------------

            ' --- Connect to Database ---------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to database, please Contact Administrator !")
                Return False
            End If
            ' ---------------------------------------------------------------------

            ' --- Generate IDs ----------------------------------------------------
            strProdAbbrv = FrontObject.RetrieveInfo("GenMst", "GenID = '035' And pGenRowID = '" & strProdID & "' ", "ISNULL(Abbrv,'__')")
            strUnitId = FrontObject.RetrieveInfo("GenMst", "GenID = '035' And pGenRowID = '" & strProdID & "' ", "ISNULL(Chrval1,'__')")
            strItemNo = CommonFxn.GenerateNewCode("ItemMst", "ItemNo", Mid(UCase(Trim(strProdAbbrv)), 1, 2))
            strNewItemID = CommonFxn.GenerateNewID("ItemMst")
            ' ---------------------------------------------------------------------

            ' --- Inser Item ------------------------------------------------------
            strQry = "Insert into ItemMst (pRowID, LocID, ItemNo, ProdID, SizeGroupID, ItemDescr, UnitID, " & _
                " IntroCode, IntroBy, TnAID, CustomerID, CustDeptID, VendorID, Status, recDirty, recEnable, recUser) " & _
                " Values ( '" & strNewItemID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strItemNo & "', '" & Trim(strProdID) & "', " & _
                " " & IIf(Trim(strSizeID) = "", "NULL", "'" & Trim(strSizeID) & "'") & ",  " & _
                " '" & Replace(Trim(strItemDescr), "'", "''") & "', " & _
                " " & IIf(Trim(strUnitId) = "", "NULL", "'" & Trim(strUnitId) & "'") & ",  " & _
                " '" & Replace(Trim(strItemRef), "'", "''") & "', " & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~16")) & ", " & _
                " " & IIf(Trim(strTnAID) = "", "NULL", "'" & Trim(strTnAID) & "'") & ",  " & _
                " " & IIf(Trim(strCustomerID) = "", "NULL", "'" & Trim(strCustomerID) & "'") & ",  " & _
                " " & IIf(Trim(strDeptID) = "", "NULL", "'" & Trim(strDeptID) & "'") & ",  " & _
                " " & IIf(Trim(strVendorID) = "", "NULL", "'" & Trim(strVendorID) & "'") & ",  " & _
                " 1, 1, 1, '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(strQry, strNewItemID, "Insertion of Item Master", "ItemMst") < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not insert Item Master record!")
                Exit Function
            End If
            ' ---------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            strItemID = Trim(strNewItemID)
            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = IIf(Trim(str0ErrCode) = "", False, True)
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Generate Sample Request "
        Private Function GenerateNewSR(ByVal sDeptID As String) As Boolean
            Dim intLoop, intPadDays, intTnADays As Integer
            Dim strNewColorRowID, strCustomersItemRef, strVendorItemRef, strQRID, strLRID, strQPAID, strDesignerID, strSizeID, strDefVal(1) As String
            Dim dtDate As Date

            intPadDays = 0 : intTnADays = 0 : strCustomersItemRef = "" : strVendorItemRef = "" : strSizeID = ""
            strQRID = "" : strLRID = "" : strQPAID = "" : strDesignerID = "" : dtDate = Now

            ' --- Get Customer's Default Values -----------------------------------
            strQry = " Select ISNULL(CurrencyID,'') As CurrencyID, ISNULL(PriceTermID,'') As PriceTermID  " & _
                " From AssoHeader Where AssociateTypeID = '01' And pRowID = '" & Trim(strCustomerID) & "' "
            '-------- Get Customer Reference Number --------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select TOP 1 CustRefNo From SampleRqstHdr " & _
                " Where CustomerID = '" & Trim(strCustomerID) & "' " & _
                "       And ItemID = '" & Trim(strItemID) & "' " & _
                "       And CustRefNo <> '' " & _
                " Order by pRowID Desc "
            '-------- Get Vendor Reference Number ----------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select TOP 1 VenRefNo From SampleRqstHdr " & _
                " Where VendorID = '" & Trim(strVendorID) & "' " & _
                "       And ItemID = '" & Trim(strItemID) & "' " & _
                "       And CustRefNo <> '' " & _
                " Order by pRowID Desc "
            '-------- Get Vendor's First QR ----------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select ISNULL(MIN(SubTeamID),'') As QRID " & _
                " From TeamAssociate " & _
                " Where AssoMainID = '02' And AssoID = '" & Trim(strVendorID) & "' "
            '-------- Get Padding Days --------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select SamplingPaddingDays, SamplingTnADays From CompanyMaster "
            '-------- Get Default Size ID -----------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select ISNULL(gdSz.chrVal3,'') as DefaultSizeID, itm.IntroBy, itm.IntroCode, " & _
                " itm.CBM,itm.Weight, itm.WeightUnit, ISNULL(gdProd.numVal6,0) As SamplingTnADays " & _
                " From ItemMst itm " & _
                " Left join GenMst gdProd On gdProd.GenID='035' And gdProd.pGenRowID = itm.ProdID " & _
                " Left join GenMst gdSz On gdSz.GenID='025' And gdSz.pGenRowID = itm.SizeGroupID " & _
                " Where itm.pRowID = '" & Trim(strItemID) & "' "
            '-------- Get First QR Team of the Business Unit ----------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select ISNULL(MIN(SubTeamID),'') As SubTeamID " & _
                " From TeamDtl Where UserType = '03' And recEnable = 1 " & _
                "       And TeamHdrID = '" & Trim(strTeamHdrID) & "' "
            '-------- Get First LR Team of the Business Unit ----------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select ISNULL(MIN(SubTeamID),'') As SubTeamID " & _
                " From TeamDtl Where UserType = '02' And recEnable = 1 " & _
                "       And TeamHdrID = '" & Trim(strTeamHdrID) & "' "
            '-------- Get First QPA Team of the Business Unit ---------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select ISNULL(MIN(SubTeamID),'') As SubTeamID " & _
                " From TeamDtl Where UserType = '04' And recEnable = 1 " & _
                "       And TeamHdrID = '" & Trim(strTeamHdrID) & "' "
            '---------------------------------------------------------------------
            '-------- Get MR Team Head User As the Designer -----------------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2 Then
                strQry &= "          " & Chr(253) & "            " & _
                    " Select ISNULL(MIN(SubTeamID),'') As SubTeamID " & _
                    " From TeamDtl Where UserType = '11' And recEnable = 1 " & _
                    "       And TeamHdrID = '" & Trim(strTeamHdrID) & "' "
            Else
                strQry &= "          " & Chr(253) & "            " & _
                    " Select sd.pRowID As SubTeamID from SubTeamDtl sd, SubTeamHdr sh " & _
                    " Where sh.pRowID = sd.SubTeamHdrID And sh.HeadUserID = sd.UserID " & _
                    " And sh.pRowID = '" & Trim(strMRTeamID) & "' "
            End If
            '---------------------------------------------------------------------
            '-------- Get System Date --------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select getdate() as sysDate "
            '---------------------------------------------------------------------

            '------------------------Freight Amount---------------------------------------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~91")) > 0 Then
                strQry &= "          " & Chr(253) & "            " & _
                    " Select Isnull(Freights,0) As FreightAmt from AssoDepartment  Where AssoID='" & strCustomerID & "' And pRowID='" & sDeptID & "'"
            Else
                strQry &= "          " & Chr(253) & "            " & _
                    " Select Isnull(FreightAmt,0) As FreightAmt from ItemMst  Where prowID='" & strItemID & "'"
            End If
            '------------------------Freight Amount---------------------------------------------

            DataSet = CommonFxn.GetData(strQry)

            ' --- Get Customer's Default Values -----------------------------------
            If DataSet.Tables(0).Rows.Count > 0 Then
                For intLoop = 0 To strDefVal.Length - 1
                    strDefVal(intLoop) = DataSet.Tables(0).Rows(0).Item(intLoop)
                Next
            End If
            If DataSet.Tables(1).Rows.Count > 0 Then
                strCustomersItemRef = DataSet.Tables(1).Rows(0).Item("CustRefNo")
            ElseIf DataSet.Tables(5).Rows.Count > 0 Then
                If DataSet.Tables(5).Rows(0).Item("IntroBy") = 1 Then
                    strCustomersItemRef = DataSet.Tables(5).Rows(0).Item("IntroCode")
                End If
            End If
            If DataSet.Tables(2).Rows.Count > 0 Then
                strVendorItemRef = DataSet.Tables(2).Rows(0).Item("VenRefNo")
            ElseIf DataSet.Tables(5).Rows.Count > 0 Then
                If DataSet.Tables(5).Rows(0).Item("IntroBy") = 2 Then
                    strVendorItemRef = DataSet.Tables(5).Rows(0).Item("IntroCode")
                End If
            End If
            If DataSet.Tables(3).Rows.Count > 0 And Trim(DataSet.Tables(3).Rows(0).Item("QRID")) <> "" Then
                strQRID = DataSet.Tables(3).Rows(0).Item("QRID")
            ElseIf DataSet.Tables(6).Rows.Count > 0 Then
                strQRID = DataSet.Tables(6).Rows(0).Item("SubTeamID")
            End If
            If DataSet.Tables(4).Rows.Count > 0 Then
                intPadDays = DataSet.Tables(4).Rows(0).Item("SamplingPaddingDays")
                intTnADays = DataSet.Tables(4).Rows(0).Item("SamplingTnADays")
            End If

            If DataSet.Tables(5).Rows.Count > 0 Then
                strSizeID = Trim(DataSet.Tables(5).Rows(0).Item("DefaultSizeID"))
                If Val(DataSet.Tables(5).Rows(0).Item("SamplingTnADays")) > 0 Then intTnADays = DataSet.Tables(5).Rows(0).Item("SamplingTnADays")
            End If

            If DataSet.Tables(7).Rows.Count > 0 Then strLRID = DataSet.Tables(7).Rows(0).Item("SubTeamID")
            If DataSet.Tables(8).Rows.Count > 0 Then strQPAID = DataSet.Tables(8).Rows(0).Item("SubTeamID")
            If DataSet.Tables(9).Rows.Count > 0 Then strDesignerID = DataSet.Tables(9).Rows(0).Item("SubTeamID")
            '---------------------------------------------------------------------

            '---------------------------------------------------------------------
            If intTnADays < intPadDays Then intTnADays = intPadDays
            dtDate = DataSet.Tables(10).Rows(0).Item("sysDate")
            dtDate = dtDate.AddDays(intTnADays - intPadDays)
            dtDate = FrontObject.GetWorkingDay(dtDate, -1)
            '---------------------------------------------------------------------

            strVendorID = IIf(blnShowVendor, Trim(Request("hdVendorID")), "") ''strVendorID = IIf(blnShowVendor, Trim(Request("hdVendorID")), strCompanyID)

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to database, please Contact Administrator !")
                Return False
            End If

            strpRowID = CommonFxn.GenerateNewID("SampleRqstHdr")
            strQry = " Insert into SampleRqstHdr (pRowID, LocID, ProdID, ItemID, ColorID, SizeID, ItemDescr, " & _
                " CustomerID, CustDeptID, CustBuyerID, CustRefNo, VendorID, VenRefNo, " & _
                " MRTeam, TeamID, QRID, LRID, QPAID, " & _
                " " & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2, "DesignerTeamID", "DesignerID") & ", " & _
                " CurrencyID, PriceTermID, " & _
                " RecvdDt, RqstDt, ReqdDt, VendorTargetDt, PaddingDays, TnADays, TnAEndDt,  " & _
                " recEnable, recDirty, recUser, recAddUser,ICBM,IWT,SmplWeightUnit, POType,FreightAmt) " & _
                " Values('" & strpRowID & "', " & _
                " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Trim(strProdID) & "', " & _
                " '" & Trim(strItemID) & "', " & _
                " " & IIf(Trim(strColorID) = "", "Null", "'" & Trim(strColorID) & "'") & ", " & _
                " " & IIf(Trim(strSizeID) = "", "Null", "'" & Trim(strSizeID) & "'") & ", " & _
                " '" & Replace(Trim(strItemDescr), "'", "''") & "', " & _
                " " & IIf(Trim(strCustomerID) = "", "Null", "'" & Trim(strCustomerID) & "'") & ", " & _
                " " & IIf(Trim(strDeptID) = "", "Null", "'" & Trim(strDeptID) & "'") & ", Null, " & _
                " '" & Replace(Trim(strCustomersItemRef), "'", "''") & "', " & _
                " " & IIf(Trim(strVendorID) = "", "'" & Trim(CommonFxn.Company.Company.Item("AssoID")) & "'", "'" & Trim(strVendorID) & "'") & ", " & _
                " '" & Replace(Trim(strVendorItemRef), "'", "''") & "', " & _
                " '" & Trim(strMRTeamID) & "', " & _
                " '" & Trim(strTeamHdrID) & "', " & _
                " " & IIf(Trim(strQRID) = "", "Null", "'" & Trim(strQRID) & "'") & ", " & _
                " " & IIf(Trim(strLRID) = "", "Null", "'" & Trim(strLRID) & "'") & ", " & _
                " " & IIf(Trim(strQPAID) = "", "Null", "'" & Trim(strQPAID) & "'") & ", " & _
                " " & IIf(Trim(strDesignerID) = "", "Null", "'" & Trim(strDesignerID) & "'") & ", " & _
                " " & IIf(Trim(strDefVal(0)) = "", "Null", "'" & strDefVal(0) & "'") & ", " & _
                " " & IIf(Trim(strDefVal(1)) = "", "Null", "'" & strDefVal(1) & "'") & ", " & _
                " getdate(), getdate(), DateAdd( d, " & (intTnADays) & ", getdate()), " & _
                " DateAdd( d, " & (intTnADays - intPadDays) & ", getdate()), " & intPadDays & ", " & intTnADays & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDate, intDtFormat), intDtFormat) & ", " & _
                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "'," & _
                " " & Val(DataSet.Tables(5).Rows(0).Item("CBM")) & "," & Val(DataSet.Tables(5).Rows(0).Item("Weight")) & ", " & _
                " " & Val(DataSet.Tables(5).Rows(0).Item("WeightUnit")) & ", '" & strPOTypeID & "',"
            If DataSet.Tables(11).Rows.Count > 0 Then
                strQry &= "" & Val(DataSet.Tables(11).Rows(0).Item("FreightAmt")) & ""
            Else
                strQry &= "0"
            End If
            strQry &= ")"
            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "SampleRqstHdr") < 0 Then
                strpRowID = ""
                ErrorCode2Msg("Could not Generate Sample Request Order!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            '---------------------------------------------------------------------

            '-------- Set Default Color ------------------------------------------
            If intIsColor > 0 And Trim(strColorID) <> "" Then
                strNewColorRowID = CommonFxn.GenerateNewID("SampleRqstColor")
                strQry = "Insert into SampleRqstColor " & _
                    " (pRowID, LocID, SRID, ColorID, recDirty, recEnable, recUser) " & _
                    " Values ('" & strNewColorRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(strpRowID) & "', " & _
                    " '" & Trim(strColorID) & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not insert the Color Record!")
                    Return False
                End If
            End If
            '---------------------------------------------------------------------

            ' --- Copy Item Cost Sheet -------------------------------------------
            If Not CopyCostSheetFromItem(strItemID, strpRowID, strCustomerID, strDeptID) Then
                ErrorCode2Msg("Could not insert Cost Sheet Dtl!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' --------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")

            Return True
        End Function

        Private Function CopyCostSheetFromItem(ByVal strItemID As String, ByVal strNewSRID As String, ByVal strCustomerID As String, ByVal strDepartmentID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSRDtlID, strNewSRTempID, strQuery_Overheads As String
            Dim dtSRDtl, dtSRTemp As DataTable





            ' -------- Load Cost Sheet -----------------------------------------
            strQry = " Select pRowID, ComponentType, SeqNo, ISNULL(MaterialID, '') As MaterialID, ISNULL(ComponentID, '') As ComponentID, " & _
                " ISNULL(ColorID, '') As ColorID, MaterialWidth, ISNULL(AddOnInfo, '') As AddOnInfo, numVal2, ComponentFormula, " & _
                " ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, numVal1, " & _
                " ISNULL(PackType, -1) As PackType, ISNULL(CalFormulaID, '') As CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, numVal3 " & _
                " From ItemCostsheet " & _
                " Where ItemID = '" & strItemID & "'  "

            '--------- Buyer Export & Vendor OverHeads-------------------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~81")) > 0 Then
                strQuery_Overheads = "Select pRowID,ComponentType As ComponentType,SeqNo,'' As MaterialID,ISNULL(ComponentID, '') As ComponentID,'' As  ColorID, "
                strQuery_Overheads &= "0 As MaterialWidth,'' As AddOnInfo,0,ComponentFormula As ComponentFormula,0 As ComponentValueModified,ComponentValue As Rate,0,0,0,(Case When ComponentFormula=1 Then ComponentValue Else 0 End) ComponentValue,0,0,'',0,0,0,0,0 "
                strQuery_Overheads &= " from AssoOverHead Where AssoHeader_ID='" & strCustomerID & "' ANd AssoDepartment_ID='" & strDepartmentID & "' And ComponentType in (8,9) "

                strQry &= " And ComponentType Not In (8,9) "
                strQry &= " Union "
                strQry &= strQuery_Overheads
            End If
            '--------- Buyer Export & Vendor OverHeads-------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtSRDtl = DataSet.Tables(0)
            '------------------------------------------------------------------


            ' -------- Insert  SR Cost Sheet ----------------------------------
            For intLoop = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleCostSheet")

                strQry = " INSERT INTO SampleCostSheet (pRowID, LocID, SRID, ComponentType, SeqNo, MaterialID, ComponentID, ColorID, MaterialWidth, AddOnInfo, " & _
                    "   numVal2, ComponentFormula, ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, " & _
                    "   numVal1, PackType, CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, recAddUser, recUser, numVal3 )" & _
                    "   Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentType") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("SeqNo") & "', " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("MaterialID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("MaterialID")) & "'") & ", " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("ComponentID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("ComponentID")) & "'") & ", " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("ColorID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("ColorID")) & "'") & ", " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("MaterialWidth") & "', " & _
                    " '" & Replace(Trim(dtSRDtl.Rows(intLoop).Item("AddOnInfo")), "'", "''") & "', " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("numVal2")) & ", " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentFormula") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentValueModified") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("Rate") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("BaseConsumption") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("WastePage") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("Consumption") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentValue") & "', " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("numVal1")) & ", " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("PackType")) & ", " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("CalFormulaID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("CalFormulaID")) & "'") & ", " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("CalFormulaL")) & ", " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("CalFormulaW")) & ", " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("CalFormulaH")) & ", " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("CalFormulaNo")) & ", " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("numVal3")) & ") "

                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

                strQry = " Select pRowID, ItemID, ItemCSRowID, ISNULL(StyleColorID, '') As SampleColorID, ISNULL(StyleSizeID, '') As SampleSizeID,  ISNULL(MaterialColorID, '') As MaterialColorID, recDirty, recEnable, recAddUser, recAddDt, recUser, recDt, ediDt " & _
                " From ItemCostsheetColorSizeDetails " & _
                " Where ItemID = '" & strItemID & "' AND ItemCSRowID = '" & dtSRDtl.Rows(intLoop).Item("pRowID") & "' "
                DataSet = CommonFxn.GetData(strQry)
                dtSRTemp = DataSet.Tables(0)

                For i As Integer = 0 To dtSRTemp.Rows.Count - 1
                    strNewSRTempID = CommonFxn.GenerateNewID("SampleCostsheetColorSizeDetails")

                    strQry = " INSERT INTO SampleCostsheetColorSizeDetails (pRowID, LocID, SRID, SRCSRowID, SampleColorID, SampleSizeID, MaterialColorID, recDirty, recEnable, recAddUser, recAddDt, recUser, recDt ) " & _
                        "   Values ( '" & strNewSRTempID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewSRID & "', " & _
                        " '" & strNewSRDtlID & "', " & _
                        " " & IIf(Trim(dtSRTemp.Rows(i).Item("SampleColorID")) = "", "null", "'" & Trim(dtSRTemp.Rows(i).Item("SampleColorID")) & "'") & ", " & _
                        " " & IIf(Trim(dtSRTemp.Rows(i).Item("SampleSizeID")) = "", "null", "'" & Trim(dtSRTemp.Rows(i).Item("SampleSizeID")) & "'") & ", " & _
                        " " & IIf(Trim(dtSRTemp.Rows(i).Item("MaterialColorID")) = "", "null", "'" & Trim(dtSRTemp.Rows(i).Item("MaterialColorID")) & "'") & ", " & _
                        " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                Next

            Next
            '------------------------------------------------------------------
            Return True
        End Function

#End Region

#Region " Copy Sample Request "
        Private Function CopySR() As Boolean
            Dim strSizeID As String
            strSizeID = ""

            ' --- Load Default Values ------------------------------------
            If strItemID <> strSrcItemID Then           ' Load Size ID
                strQry = " Select ISNULL(gdSz.chrVal3,'') as DefaultSizeID, itm.IntroBy, itm.IntroCode " & _
                    " From ItemMst itm " & _
                    " Left join GenMst gdSz On gdSz.GenID='025' And gdSz.pGenRowID = itm.SizeGroupID " & _
                    " Where itm.pRowID = '" & Trim(strItemID) & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then strSizeID = Trim(DataSet.Tables(0).Rows(0).Item("DefaultSizeID"))
            End If
            ' ------------------------------------------------------------

            ' == Copy Sample Request =========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to database, please Contact Administrator !")
                Return False
            End If

            ' --- Copy SR Hdr --------------------------------------------
            strpRowID = CommonFxn.GenerateNewID("SampleRqstHdr")
            strQry = " Insert into SampleRqstHdr (pRowID, LocID, ItemID, ItemDescr, CompanyID, ColorID, SizeID, SampleTypeID, IsPriceOkay, Remarks, " & _
                " CustomerID, CustDeptID, BuyerID, CustBuyerID, CustRefNo, CustRefNo2, SampleSubRefID, SampleRefOrderNo, VendorID, VendorID2, ThemeID, VenMerchID, VenRefNo, " & _
                " MRTeam, TeamID, QRID, QPAID, LRID, DesignerID, DesignerTeamID, SeasonID, POSeasonID, CurrencyID, PriceTermID, PaymentTermID, " & _
                " SmplCost, ExpOrderQty, ExpOrderValue, ExpOrderDt, ExpOrderShipDt, " & _
                " RecvdDt, RqstDt, ReqdDt, VendorTargetDt, PaddingDays, TnADays, TnAEndDt, " & _
                " SampleStatusDescr, SmplDescr, SmplDimn, SmplUPCValue, SmplUPC, SmplCBM, SmplWeight, SmplWeightUnit, SQty, DispatchedQty, " & _
                " ICBM, IWt, IDimension, IDimn, UPC, UPCValue, " & _
                " IPQty, IPCBM, IPWt, IPDescr, IPDimn, IPMargin, IPNo, InnerBarCode, InnerBarCodeValue, InnerPly, " & _
                " OPQty, OPCBM, OPWt, OpWtDescr, OPDescr, OPDescr2, OPMargin, MstPackBarCode, MstPackBarCodeValue, MasterPly, IDescr, MPType, " & _
                " PalletQty, PalletCBM, PalletWt, PalletDescr, PalletDimn, PalletBarCode, PalletBarCodeValue, " & _
                " ItQtyContainer1, ItQtyContainer2, ItQtyContainer3, ItQtyContainer4, PBaseMaterial, " & _
                " SBaseMaterial, SelfRefID, SRRateRowID, SRImageRowID, Status, recStatusDt, " & _
                " recEnable, recDirty, recUser, recAddUser, Cost1, Cost2, Cost8, Cost9, POType) " & _
                " Select '" & strpRowID & "' as pRowID, '" & CommonFxn.ApplicationValues.Item("Location") & "' As LocID, " & _
                " '" & Trim(strItemID) & "' As ItemID, " & _
                " '" & Replace(Trim(strItemDescr), "'", "''") & "' As ItemDescr, CompanyID, " & _
                " " & IIf(Trim(strColorID) = "", "Null", "'" & Trim(strColorID) & "'") & " As ColorID, " & _
                " " & IIf(strItemID <> strSrcItemID, "SizeID", IIf(Trim(strSizeID) = "", "Null", "'" & Trim(strSizeID) & "'")) & " AsSizeID, " & _
                " SampleTypeID, 0, Remarks, " & _
                " CustomerID, CustDeptID, BuyerID, CustBuyerID, CustRefNo, CustRefNo2, SampleSubRefID, SampleRefOrderNo, " & _
                " '" & IIf(Trim(strVendorID) <> "", Trim(strVendorID), Trim(CommonFxn.Company.Company.Item("AssoID"))) & "' As VendorID, VendorID2, ThemeID, " & _
                " " & IIf(strVendorID <> strSrcVendorID, "null", "VenMerchID") & " As VenMerchID, " & _
                " " & IIf(strVendorID <> strSrcVendorID, "''", "VenRefNo") & " As VenRefNo, " & _
                " MRTeam, TeamID, QRID, QPAID, LRID, DesignerID, DesignerTeamID, SeasonID, POSeasonID, CurrencyID, PriceTermID, PaymentTermID, " & _
                " SmplCost, ExpOrderQty, ExpOrderValue, ExpOrderDt, ExpOrderShipDt, " & _
                " RecvdDt, RqstDt, ReqdDt, VendorTargetDt, PaddingDays, TnADays, TnAEndDt, " & _
                " '', SmplDescr, SmplDimn, SmplUPCValue, SmplUPC, SmplCBM, SmplWeight, SmplWeightUnit, SQty, 0, " & _
                " ICBM, IWt, IDimension, IDimn, UPC, UPCValue, " & _
                " IPQty, IPCBM, IPWt, IPDescr, IPDimn, IPMargin, IPNo, InnerBarCode, InnerBarCodeValue, InnerPly, " & _
                " OPQty, OPCBM, OPWt, OpWtDescr, OPDescr, OPDescr2, OPMargin, MstPackBarCode, MstPackBarCodeValue, MasterPly, IDescr, MPType, " & _
                " PalletQty, PalletCBM, PalletWt, PalletDescr, PalletDimn, PalletBarCode, PalletBarCodeValue, " & _
                " ItQtyContainer1, ItQtyContainer2, ItQtyContainer3, ItQtyContainer4, PBaseMaterial, " & _
                " SBaseMaterial, '" & strSrcSRID & "' As SelfRefID, null, null, '00', recStatusDt, " & _
                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', Cost1, Cost2, Cost8, Cost9, POType " & _
                " From SampleRqstHdr " & _
                " Where pRowID = '" & strSrcSRID & "' "
            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "SampleRqstHdr") < 0 Then
                strpRowID = ""
                ErrorCode2Msg("Could not Generate Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' --- Copy Color List ----------------------------------------
            If Not CopySRColors(strSrcSRID, strpRowID, strColorID) Then
                ErrorCode2Msg("Could not Copy Color Matrix of Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' --- Copy Product Specifications ----------------------------
            If strProdID = strSrcProdID Then
                If Not CopySRProductSpecifications(strSrcSRID, strpRowID) Then
                    ErrorCode2Msg("Could not Copy Product Specifications of Sample Request!!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return False
                End If
            End If
            ' ------------------------------------------------------------

            ' --- Copy Component List ------------------------------------
            If Not CopySRComponents(strSrcSRID, strpRowID) Then
                ErrorCode2Msg("Could not Copy Component Matrix of Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' --- Copy Images --------------------------------------------
            If Not CopySRImages(strSrcSRID, strpRowID) Then
                ErrorCode2Msg("Could not Copy Images of Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' --- Copy Prices --------------------------------------------
            If Not CopySRPriceQuote(strSrcSRID, strpRowID) Then
                ErrorCode2Msg("Could not Copy Price Quotes of Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' --- Copy Technical Specifications --------------------------
            If Not CopySRTechSpec(strSrcSRID, strpRowID) Then
                ErrorCode2Msg("Could not Copy Technical Specifications of Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' --- Copy Critical Analysis & Call-Outs ---------------------
            If Not CopySRCritalAnalysis(strSrcSRID, strpRowID) Then
                ErrorCode2Msg("Could not Copy Critical Analysis & Call-Outs  of Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' --- Copy T & A Calendar ------------------------------------
            If Not CopySRTnA(strSrcSRID, strpRowID) Then
                ErrorCode2Msg("Could not Copy T & A of Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' --- Copy SR Enclosures -------------------------------------
            If Not POFxn.CopyEnclosures("61", strSrcSRID, strpRowID) Then
                ErrorCode2Msg("Could not Copy Enclosures of Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' --- Copy SR Comments ---------------------------------------
            If Not POFxn.CopyComments("61", strSrcSRID, strpRowID) Then
                ErrorCode2Msg("Could not Copy Comment of Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' --- Copy SR Cost Sheet -------------------------------------
            If Not CopySRCostSheet(strSrcSRID, strpRowID) Then
                ErrorCode2Msg("Could not Copy Cost Sheet of Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' --- Copy SR Selling Price Dtl ------------------------------
            If Not CopySellingPrice(strSrcSRID, strpRowID) Then
                ErrorCode2Msg("Could not Copy Selling Price Dtl of Sample Request!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            ' ------------------------------------------------------------

            ' ================================================================================================
            CommonFxn.ExecuteQuery("Commit Tran")
            Return True
        End Function
        Private Function CopySRColors(ByVal strSRID As String, ByVal strNewSRID As String, ByVal strDefaultColorSRID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSRDtlID As String
            Dim dtSRDtl As DataTable
            Dim blnDefaultColorAdded As Boolean

            ' -------- Load Colors --------------------------------------------
            strQry = " Select SRC.pRowID, SRC.ColorID " & _
                " From SampleRqstColor SRC " & _
                " Where SRC.SRID = '" & strSRID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtSRDtl = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Colors ------------------------------------------
            blnDefaultColorAdded = False
            For intLoop = 0 To dtSRDtl.Rows.Count - 1
                If Not blnDefaultColorAdded Then blnDefaultColorAdded = Trim(dtSRDtl.Rows(intLoop).Item("ColorID")) = Trim(strDefaultColorSRID)
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleRqstColor")
                strQry = "Insert into SampleRqstColor (pRowID, LocID, SRID, ColorID, recAddUser, recUser) " & _
                    " Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', '" & Replace(dtSRDtl.Rows(intLoop).Item("ColorID"), "'", "''") & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next
            '------------------------------------------------------------------

            ' -------- Insert Default Colors ----------------------------------
            If Not blnDefaultColorAdded Then
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleRqstColor")
                strQry = "Insert into SampleRqstColor (pRowID, LocID, SRID, ColorID, recAddUser, recUser) " & _
                    " Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', '" & Replace(strDefaultColorSRID, "'", "''") & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If
            '------------------------------------------------------------------

            Return True
        End Function
        Private Function CopySRComponents(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSRDtlID As String
            Dim dtSRDtl As DataTable

            ' -------- Load Components ----------------------------------------
            strQry = " Select SRC.pRowID, SRC.CompDescr, SRC.SourceDescr " & _
                " From SampleComponent SRC " & _
                " Where SRC.SRID = '" & strSRID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtSRDtl = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Components --------------------------------------
            For intLoop = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleComponent")
                strQry = "Insert into SampleComponent (pRowID, LocID, SRID, CompDescr, SourceDescr, recAddUser, recUser) " & _
                    " Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', '" & Replace(dtSRDtl.Rows(intLoop).Item("CompDescr"), "'", "''") & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("SourceDescr"), "'", "''") & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next
            '------------------------------------------------------------------

            Return True
        End Function
        Private Function CopySRProductSpecifications(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSRDtlID As String
            Dim dtSRDtl As DataTable

            ' -------- Load Specifications ------------------------------------
            strQry = " Select SRC.pRowID, SRC.ProdSpecsID, SRC.Descr " & _
                " From SampleRqstProdSpecs SRC " & _
                " Where SRC.SRID = '" & strSRID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtSRDtl = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Specifications ----------------------------------
            For intLoop = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleRqstProdSpecs")
                strQry = "Insert into SampleRqstProdSpecs (pRowID, LocID, SRID, ProdSpecsID, Descr, recAddUser, recUser) " & _
                    " Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', '" & Replace(dtSRDtl.Rows(intLoop).Item("ProdSpecsID"), "'", "''") & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("Descr"), "'", "''") & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next
            '------------------------------------------------------------------

            Return True
        End Function
        Private Function CopySRImages(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSRDtlID, strDefaultDtlID As String
            Dim dtSRDtl As DataTable

            strDefaultDtlID = ""
            ' -------- Load Images ---------------------------------------------
            strQry = " Select SI.pRowID, SI.Title, SI.ImageName, SI.ImageExtn, " & _
                " ISNULL(SR.SRImageRowID,'') As SRImageRowID " & _
                " From SampleRqstImage SI " & _
                " Inner Join SampleRqstHdr SR on SR.pRowID = SI.SRID " & _
                " Where SI.SRID = '" & strSRID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtSRDtl = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Images ------------------------------------------
            For intLoop = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleRqstImage")
                strQry = "Insert into SampleRqstImage (pRowID, LocID, SRID, Title, ImageName, ImageExtn, recAddUser, recUser) " & _
                    " Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("Title"), "'", "''") & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("ImageName"), "'", "''") & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("ImageExtn"), "'", "''") & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                If dtSRDtl.Rows(intLoop).Item("pRowID") = dtSRDtl.Rows(intLoop).Item("SRImageRowID") Then strDefaultDtlID = strNewSRDtlID
            Next
            '------------------------------------------------------------------
            ' -------- Update SR Hdr for Default Image ID ---------------------
            strQry = " Update SampleRqstHdr set SRImageRowID = " & IIf(Trim(strDefaultDtlID) = "", "null", "'" & Trim(strDefaultDtlID) & "'") & " " & _
                " Where pRowID = '" & strNewSRID & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function CopySRPriceQuote(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSRDtlID, strDefaultDtlID As String
            Dim dtSRDtl As DataTable

            strDefaultDtlID = ""
            ' -------- Load Prices ---------------------------------------------
            strQry = " Select SP.pRowID, SP.QtyVolDescr, SP.QtyVolume, SP.TargetCost, SP.QuotedPrice, SP.Remarks, " & _
                " ISNULL(SR.SRRateRowID,'') As SRRateRowID " & _
                " From SampleRqstRate SP " & _
                " Inner Join SampleRqstHdr SR on SR.pRowID = SP.SRID " & _
                " Where SP.SRID = '" & strSRID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtSRDtl = DataSet.Tables(0)
            '------------------------------------------------------------------
            ' -------- Insert Prices ------------------------------------------
            For intLoop = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("sampleRqstRate")
                strQry = "Insert into sampleRqstRate (pRowID, LocID, SRID, " & _
                    " QtyVolDescr, QtyVolume, TargetCost, QuotedPrice, Remarks, recAddUser, recUser) " & _
                    " Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("QtyVolDescr"), "'", "''") & "', " & _
                    " " & dtSRDtl.Rows(intLoop).Item("QtyVolume") & ", " & _
                    " " & dtSRDtl.Rows(intLoop).Item("TargetCost") & ", " & _
                    " " & dtSRDtl.Rows(intLoop).Item("QuotedPrice") & ", " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("Remarks"), "'", "''") & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                If dtSRDtl.Rows(intLoop).Item("pRowID") = dtSRDtl.Rows(intLoop).Item("SRRateRowID") Then strDefaultDtlID = strNewSRDtlID
            Next
            '------------------------------------------------------------------
            ' -------- Update SR Hdr for Default Price Slab ID ----------------
            strQry = " Update SampleRqstHdr set SRRateRowID = " & IIf(Trim(strDefaultDtlID) = "", "null", "'" & Trim(strDefaultDtlID) & "'") & " " & _
                " Where pRowID = '" & strNewSRID & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function CopySRTechSpec(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSRDtlID As String
            Dim dtSRDtl As DataTable

            ' -------- Load Technical Specifications --------------------------
            strQry = " Select pRowID, TemplateTypeID, ISNULL(TemplateID,'') As TemplateID, " & _
                " Title, FileName, FileExt, ExtractDescr, " & _
                " ISNULL(recApproveUser,'') As recApproveUser, recApproveDt " & _
                " From SampleRqstTechSpecs " & _
                " Where SRID = '" & strSRID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtSRDtl = DataSet.Tables(0)
            '------------------------------------------------------------------
            ' -------- Insert Technical Specifications ------------------------
            For intLoop = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleRqstTechSpecs")
                strQry = "Insert into SampleRqstTechSpecs (pRowID, LocID, SRID, " & _
                    " TemplateTypeID, TemplateID, Title, FileName, FileExt, ExtractDescr, " & _
                    " recApproveUser, recApproveDt, recAddUser, recUser) " & _
                    " Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', " & _
                    " '" & Trim(dtSRDtl.Rows(intLoop).Item("TemplateTypeID")) & "', " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("TemplateID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("TemplateID")) & "'") & ", " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("Title"), "'", "''") & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("FileName"), "'", "''") & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("FileExt"), "'", "''") & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("ExtractDescr"), "'", "''") & "', " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("recApproveUser")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("recApproveUser")) & "'") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtSRDtl.Rows(intLoop).Item("recApproveDt"), intDtFormat), intDtFormat) & ", " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function CopySRCritalAnalysis(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSRDtlID As String
            Dim dtSRDtl As DataTable

            ' -------- Load Crital Analysis -----------------------------------
            strQry = " Select pRowID, DefectType, DefectDescr, ISNULL(ActivityID,'') As ActivityID, IsCritical, IsMajor, IsMinor " & _
                " From SampleRqstCritical " & _
                " Where SRID = '" & strSRID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtSRDtl = DataSet.Tables(0)
            '------------------------------------------------------------------
            ' -------- Insert Crital Analysis ---------------------------------
            For intLoop = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleRqstCritical")
                strQry = "Insert into SampleRqstCritical (pRowID, LocID, SRID, " & _
                    " DefectType, DefectDescr, ActivityID, IsCritical, IsMajor, IsMinor, recAddUser, recUser) " & _
                    " Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("DefectType"), "'", "''") & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("DefectDescr"), "'", "''") & "', " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("ActivityID")) = "", "NULL", "'" & Trim(dtSRDtl.Rows(intLoop).Item("ActivityID")) & "'") & ", " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("IsCritical")) & ", " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("IsMajor")) & ", " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("IsMinor")) & ", " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function CopySRTnA(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSRDtlID As String
            Dim dtSRDtl As DataTable

            ' -------- Load T n A ----------------------------------------------
            strQry = " Select pRowID, ActivityID, ISNULL(SmplTnA.SRColorRowID,'') As SRColorRowID, ISNULL(SmplTnA.SRComponentRowID,'') As SRComponentRowID, " & _
                "   NotRqd, SubTeamType, SubTeamID, JointResponsibilityID, StartEstimatedDt, EstimatedDt, StartActualDt, ActualDt, Remarks " & _
                " From SmplTnA " & _
                " Where SRID = '" & strSRID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtSRDtl = DataSet.Tables(0)
            '------------------------------------------------------------------
            ' -------- Insert  T n A ------------------------------------------
            For intLoop = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("SmplTnA")
                strQry = "Insert into SmplTnA (pRowID, LocID, SRID, ActivityID, SRColorRowID, SRComponentRowID, " & _
                    " NotRqd, SubTeamType, SubTeamID, JointResponsibilityID, StartEstimatedDt, EstimatedDt, StartActualDt, ActualDt, Remarks, recUser) " & _
                    " Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', " & _
                    " '" & Replace(Trim(dtSRDtl.Rows(intLoop).Item("ActivityID")), "'", "''") & "', " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("SRColorRowID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("SRColorRowID")) & "'") & ", " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("SRComponentRowID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("SRComponentRowID")) & "'") & ", " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("NotRqd")) & ", " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("SubTeamType"), "'", "''") & "', " & _
                    " '" & Replace(dtSRDtl.Rows(intLoop).Item("SubTeamID"), "'", "''") & "', " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("JointResponsibilityID")) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtSRDtl.Rows(intLoop).Item("StartEstimatedDt"), intDtFormat), intDtFormat) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtSRDtl.Rows(intLoop).Item("EstimatedDt"), intDtFormat), intDtFormat) & ", " & _
                    " null, null, " & _
                    " '" & Replace(Trim(dtSRDtl.Rows(intLoop).Item("Remarks")), "'", "''") & "', " & _
                    " '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function CopySRCostSheet(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSRDtlID, strNewSRTempID As String
            Dim dtSRDtl, dtSRTemp As DataTable

            ' -------- Load Cost Sheet -----------------------------------------
            strQry = " SELECT pRowID, ComponentType, SeqNo, ISNULL(MaterialID, '') As MaterialID, ISNULL(ComponentID, '') As ComponentID, " & _
                " ISNULL(ColorID, '') As ColorID, MaterialWidth, ISNULL(AddOnInfo, '') As AddOnInfo, numVal2, ComponentFormula, " & _
                " ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, numVal1, " & _
                " ISNULL(CalFormulaID, '') As CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, numVal3 " & _
                " FROM SampleCostSheet " & _
                " WHERE SRID = '" & strSRID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtSRDtl = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert  SR Cost Sheet ----------------------------------
            For intLoop = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleCostSheet")

                strQry = " INSERT INTO SampleCostSheet (pRowID, LocID, SRID, ComponentType, SeqNo, MaterialID, ComponentID, ColorID, MaterialWidth, AddOnInfo, " & _
                    "   numVal2, ComponentFormula, ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, " & _
                    "   numVal1, CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, recAddUser, recUser, numVal3 )" & _
                    "   VALUES ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentType") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("SeqNo") & "', " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("MaterialID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("MaterialID")) & "'") & ", " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("ComponentID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("ComponentID")) & "'") & ", " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("ColorID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("ColorID")) & "'") & ", " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("MaterialWidth") & "', " & _
                    " '" & Replace(Trim(dtSRDtl.Rows(intLoop).Item("AddOnInfo")), "'", "''") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("numVal2") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentFormula") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentValueModified") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("Rate") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("BaseConsumption") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("WastePage") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("Consumption") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentValue") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("numVal1") & "', " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("CalFormulaID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("CalFormulaID")) & "'") & ", " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("CalFormulaL") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("CalFormulaW") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("CalFormulaH") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("CalFormulaNo") & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("numVal3") & "' ) " & _
                    ""
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

                strQry = " SELECT pRowID, SRID, SRCSRowID, ISNULL(SampleColorID, '') As SampleColorID, ISNULL(SampleSizeID, '') As SampleSizeID, " & _
                    "ISNULL(MaterialColorID, '') As MaterialColorID, recDirty, recEnable, recAddUser, recAddDt, recUser, recDt, ediDt " & _
                    " FROM SampleCostsheetColorSizeDetails " & _
                    " WHERE SRID = '" & strSRID & "' AND SRCSRowID = '" & dtSRDtl.Rows(intLoop).Item("pRowID") & "' "
                DataSet = CommonFxn.GetData(strQry)
                dtSRTemp = DataSet.Tables(0)

                For i As Integer = 0 To dtSRTemp.Rows.Count - 1
                    strNewSRTempID = CommonFxn.GenerateNewID("SampleCostsheetColorSizeDetails")

                    strQry = " INSERT INTO SampleCostsheetColorSizeDetails (pRowID, LocID, SRID, SRCSRowID, SampleColorID, SampleSizeID, " & _
                        " MaterialColorID, recDirty, recEnable, recAddUser, recAddDt, recUser, recDt ) " & _
                        " VALUES ( '" & strNewSRTempID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewSRID & "', " & _
                        " '" & strNewSRDtlID & "', " & _
                        " " & IIf(Trim(dtSRTemp.Rows(i).Item("SampleColorID")) = "", "null", "'" & Trim(dtSRTemp.Rows(i).Item("SampleColorID")) & "'") & ", " & _
                        " " & IIf(Trim(dtSRTemp.Rows(i).Item("SampleSizeID")) = "", "null", "'" & Trim(dtSRTemp.Rows(i).Item("SampleSizeID")) & "'") & ", " & _
                        " " & IIf(Trim(dtSRTemp.Rows(i).Item("MaterialColorID")) = "", "null", "'" & Trim(dtSRTemp.Rows(i).Item("MaterialColorID")) & "'") & ", " & _
                        " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                Next

            Next
            '------------------------------------------------------------------
            Return True
        End Function

        Private Function CopySellingPrice(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim strQry, strNewSRDtlID As String
            Dim dtSRDtl As DataTable

            ' -------- Load SR Pricing Dtl ------------------------------------
            strQry = "SELECT pRowID, LocID, SRID, PaymentTermID, PriceTermID, CurrencyID, ConvertionRate, MinOrderQty, Price, ComputedPrice, " & _
                " Remarks, ComponentValueModified, Computable, 1 As IsIncluded , recDirty, recEnable " & _
                " FROM SampleSellingPrice " & _
                " WHERE SRID = '" & Trim(strSRID) & "'"
            DataSet = CommonFxn.GetData(strQry)
            dtSRDtl = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert SR Pricing Dtl ----------------------------------
            For i = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleSellingPrice")
                strQry = " INSERT INTO SampleSellingPrice (pRowID, LocID, SRID, PaymentTermID, PriceTermID, " & _
                        " CurrencyID, ConvertionRate, MinOrderQty, Price, ComputedPrice, Remarks, ComponentValueModified, " & _
                        " Computable, recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                        " VALUES ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewSRID & "', " & _
                        " '" & Trim(dtSRDtl.Rows(i).Item("PaymentTermID")) & "', " & _
                        " '" & Trim(dtSRDtl.Rows(i).Item("PriceTermID")) & "', " & _
                        " '" & Trim(dtSRDtl.Rows(i).Item("CurrencyID")) & "', " & _
                        " '" & Val(dtSRDtl.Rows(i).Item("ConvertionRate")) & "', " & _
                        " '" & Val(dtSRDtl.Rows(i).Item("MinOrderQty")) & "', " & _
                        " " & Val(dtSRDtl.Rows(i).Item("Price")) & ", " & _
                        " " & Val(dtSRDtl.Rows(i).Item("ComputedPrice")) & ", " & _
                        " '" & Replace(Trim(dtSRDtl.Rows(i).Item("Remarks")), "'", "''") & "', " & _
                        " '" & Val(dtSRDtl.Rows(i).Item("ComponentValueModified")) & "', " & _
                        " '" & Val(dtSRDtl.Rows(i).Item("Computable")) & "', " & _
                        " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next
            '------------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SmplAddEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SMPLADDENTRY', SmplAddEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            



            ''------------------Script for Auto Complete Product Added By Niraj 27 May 2015-----------------------------''

            sbScript.Append("   $(document).ready(function () { " & vbNewLine)
            sbScript.Append("   SearchProduct();" & vbNewLine)
            sbScript.Append("   });   function SearchProduct() {" & vbNewLine)
            ''sbScript.Append("   $('.autosuggest').autocomplete({" & vbNewLine)
            sbScript.Append("   $('#hdProduct').autocomplete({" & vbNewLine)
            sbScript.Append("   source: function (request, response) {" & vbNewLine)
            sbScript.Append("  $.ajax({" & vbNewLine)
            sbScript.Append("    url: 'WebService.asmx/GetProduct'," & vbNewLine)
            sbScript.Append("    data: ""{'prefix':'"" + document.getElementById('hdProduct').value + ""'}"", " & vbNewLine)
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
            sbScript.Append("   $('#hdProductID').val(i.item.val);" & vbNewLine)
            '' sbScript.Append("   $('#hdProduct').val(i.item.label);" & vbNewLine)
            sbScript.Append("  }, " & vbNewLine)
            sbScript.Append("  minLength: 1" & vbNewLine)
            sbScript.Append("  }) " & vbNewLine)
            sbScript.Append("  }; " & vbNewLine)

            ''-------------------------------------------------------------------------------------------------------------------------''
            ''------------------Script for Auto Complete Vendor Added By Niraj 27 May 2015-----------------------------''

            sbScript.Append("   $(document).ready(function () { " & vbNewLine)
            sbScript.Append("   SearchVendor();" & vbNewLine)
            sbScript.Append("   });   function SearchVendor() {" & vbNewLine)
            '' sbScript.Append("   $('.autosuggest').autocomplete({" & vbNewLine)
            sbScript.Append("   $('#hdVendor').autocomplete({" & vbNewLine)
            sbScript.Append("   source: function (request, response) {" & vbNewLine)
            sbScript.Append("  $.ajax({" & vbNewLine)
            sbScript.Append("    url: 'WebService.asmx/GetVendor'," & vbNewLine)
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

            ''-------------------------------------------------------------------------------------------------------------------------''




            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
