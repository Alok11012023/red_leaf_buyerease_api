Namespace BuyerEaseBH

    Partial Class AssoRight
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset, ds As New DataSet
        Public dtDtl As DataTable

        Public strGenTypeID, strOptionID, strParam, strAssoType, strAssoID, strCustID, strVal As String
        Public strAssoDescr, strFormName, strRemoveStatus, strUserID, strUserQry As String
        Public strSearch, strAddon, strParamString, strParamText, arrParamString() As String
        Public intAssoMode, intDelete, intLoop, intDtFormat, intMode, intOpenMode, intPageSize, intSelectedPage, intTotalPages, intTotalAsso As Integer
        Public IsMRPEnable As Boolean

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
            'Put user code to initialize the page here  
            Ajax.Utility.RegisterTypeForAjax(GetType(AssoRight))
            Dim strQry, arrParam() As String
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '-----------------------------------------

            strGenTypeID = Trim(Request("GenTypeID"))
            strOptionID = Trim(Request("OptionId"))
            strParam = Trim(Request("Param"))
            'strAssoType = Trim(Request("AssoType"))
            strAssoType = Trim(Request("AssociateTypeID"))
            strAssoID = Trim(Request("AssoID"))
            intOpenMode = Request("OpenMode")
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If CommonFxn.User.ContactType > 0 Then
                strAssoType = IIf(CommonFxn.User.ContactType = 2, "02", "01")
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            arrParam = Split(strParam, "|")
            If arrParam.Length < 2 Then ReDim Preserve arrParam(1)
            intAssoMode = IIf(Val(arrParam(0)) = 2, 2, 1)

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            ' -- Advance Search String -------------------------------------
            'strStyleID = Trim(Request("hdStyleID"))
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            ' --------------------------------------------------------------

            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next

            ' -- Check User Access Rights ----------------------------------
            strQry = " Select sys.MainDescr, sys.Form as FormName " & _
                " From sysData22 sys " & _
                " Inner Join UserRight us on us.OptionID = '" & strOptionID & "' " & _
                "       And Us.UserID='" & CommonFxn.User.ID & "' and us.ExtraParam = sys.SubID " & _
                " Where sys.GenID = '31' And sys.MainID = '" & strGenTypeID & "' "
            If intAssoMode = 2 Then strQry &= " And sys.Form <> '' "
            strQry = strQry & " Order By sys.SubID "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count < 1 Then Response.Redirect(CommonFxn.GErrorPage)
            ' --------------------------------------------------------------

            strAssoDescr = Dataset.Tables(0).Rows(0).Item("MainDescr")
            strFormName = Dataset.Tables(0).Rows(0).Item("FormName")

            If Not Page.IsPostBack Then
                If Not FillAssoType() Then Response.Redirect(CommonFxn.GErrorPage)
                Buttgo_ServerClick(sender, e)
            End If

            dtDtl = FillData()
            Me.Title = cboAssoType.SelectedItem.Text & " Setup"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            ' 0 - Consolidated View; 1 - Contact View; 2 - Address View
            btnView.Value = IIf(CommonFxn.User.UserPreferences.Item("AssoView" & cboAssoType.SelectedItem.Value) = 2, "Consolidated View", IIf(CommonFxn.User.UserPreferences.Item("AssoView" & cboAssoType.SelectedItem.Value) = 1, "Address View", "Contact View"))
            btnView.Visible = InStr("__91__", cboAssoType.SelectedItem.Value) < 1
            BuildClientSideScript()
        End Sub
        Protected Sub btnView_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnView.ServerClick
            ' --- Set User Preferences -------------------------------------------------
            FrontObject.SetCollection(CommonFxn.User.UserPreferences, IIf(CommonFxn.User.UserPreferences.Item("AssoView" & cboAssoType.SelectedItem.Value) = 2, 0, IIf(CommonFxn.User.UserPreferences.Item("AssoView" & cboAssoType.SelectedItem.Value) = 1, 2, 1)), "AssoView" & cboAssoType.SelectedItem.Value)
            CommonFxn.ExecuteQuery("Update UserMaster set AssoView" & cboAssoType.SelectedItem.Value & " = " & CommonFxn.User.UserPreferences.Item("AssoView" & cboAssoType.SelectedItem.Value) & " Where pUserID = '" & CommonFxn.User.ID & "' ")
            ' --------------------------------------------------------------------------

            ' --- Reload Data ----------------------------------------------------------
            dtDtl = FillData()
            ' --------------------------------------------------------------------------
        End Sub
        Private Sub Buttgo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles Buttgo.ServerClick, cboAssoType.SelectedIndexChanged
            intSelectedPage = 0
        End Sub
        Private Function FillAssoType() As Boolean
            '----- Rules & Policy by MRP Applicable if IsMRPEnabled = false then Supplier, processor, jobworker not show in AssociateNav Dropdownlist--------'
            IsMRPEnable = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~46")) > 0 '----- Added by vivek singh --- on 25-jun-2015-- For GMAX
            Dim strQry As String
            strQry = " Select SubID, SubDescr from Sysdata22 " & _
                " Where GenID = '31' And MainID = '" & strGenTypeID & "' "
            '----- Added by vivek singh --- on 25-jun-2015-- For GMAX
            If IsMRPEnable = False Then
                strQry = strQry & "And subid not in ('16','17','18') "
            End If
            '-----End--- on 25-jun-2015-- For GMAX
            strQry = strQry & " Order by SubID "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count < 1 Then Return False

            FrontObject.FillDropDown(cboAssoType, Dataset.Tables(0))
            FrontObject.FindDropDown(cboAssoType, strAssoType)
            cboAssoType.Visible = (Trim(strAssoType) = "" Or cboAssoType.SelectedValue <> Trim(strAssoType)) And cboAssoType.Items.Count > 1
            Return True
        End Function
#End Region

#Region " Fill Data "
        Private Function FillData() As DataTable
            Dim strSql, strValue As String

            intTotalAsso = Val(FrontObject.RetrieveInfo("AssoHeader", "AssociateTypeID = '" & cboAssoType.SelectedItem.Value & "'", "Count(*)"))

            ' -- Load Header ---------------------------------------------------------------
            strSql = "Select AssH.pRowID, AssH.DisplayName, AssH.Name, AssH.Abbrv, " & _
                " ISNULL(GroupCompany.SubDescr,'') as Group_Company, " & _
                " ISNULL(AssoCategory.SubDescr,'') as AssoCategory, " & _
                " ISNULL(Address.Address,'') As Address, ISNULL(Address.City,'') As City, " & _
                " ISNULL(Address.Zip,'') As Zip, ISNULL(Address.State,'') As State, " & _
                " ISNULL(Address.CountryID,'') As CountryID, ISNULL(gdCountry.MainDescr,'') as CountryName, " & _
                " ISNULL(Address.ZoneID,'') As ZoneID, ISNULL(Zone.MainDescr,'') as Zone, " & _
                " ISNULL(Address.CountryCode,'') as CountryCode, ISNULL(Address.CityCode,'') as CityCode, " & _
                " ISNULL(Address.PhoneNo1,'') As PhoneNo1, ISNULL(Address.PhoneNo2,'') As PhoneNo2, " & _
                " ISNULL(Address.PhoneNo3,'') As PhoneNo3, Case When '" & cboAssoType.SelectedItem.Value & "'='02' Then ISNULL(AH.ST,'') Else  ISNULL(Address.Fax,'') End  Fax, " & _
                " ISNULL(Address.Email,'') As Email, ISNULL(Address.WebURL,'') As WebURL, " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = AssH.AssociateTypeID And e1.ContextID = AssH.pRowID) As EnclCount, " & _
                " AssH.ColorID, AssH.recEnable " & _
                " From AssoHeaderEx AssH " & _
                " Left join AssoHeader AH On AH.pRowID=AssH.pRowID" & _
                " Left join GenMst GroupCompany On GroupCompany.GenID='040' And GroupCompany.pGenRowID=AssH.GroupID " & _
                " Left join GenMst AssoCategory On AssoCategory.GenID='305' And AssoCategory.pGenRowID=AssH.CategoryID " & _
                "       And AssoCategory.MainID = '" & cboAssoType.SelectedValue & "' " & _
                " Left join GenMst Currency On Currency.GenID='180' and Currency.pGenRowID=AssH.CurrencyId " & _
                " Left join GenMst PriceTerm On PriceTerm.GenID='165' and PriceTerm.pGenRowID=AssH.PriceTermID " & _
                " Left join GenMst PayTerm On PayTerm.GenID='170' and PayTerm.pGenRowID=AssH.PayTermID " & _
                " Left join GenMst ShipMode On ShipMode.GenID='175' and ShipMode.pGenRowID=AssH.ShipViaID " & _
                " Left join AssoAddress Address On Address.AssoID = AssH.pRowID and Address.AddrType='01' " & _
                " Left join gdCountry gdCountry on gdCountry.pGenRowID = Address.CountryID " & _
                " Left join GenMst Zone on Zone.GenID = '205' And Zone.pGenRowID = Address.ZoneID " & _
                " Where AssH.AssociateTypeID = '" & cboAssoType.SelectedValue & "' "
            If CommonFxn.User.ContactType > 0 Then
                strSql = strSql & " And AssH.pRowID = '" & CommonFxn.User.ContactID & "' "
            End If

            ' ========== Advance Search =============================================================================
            ' --- Period -------------------------------
            If Val(arrParamString(21)) > 0 And Val(arrParamString(24)) > 0 Then
                strValue = IIf(Val(arrParamString(21)) = 3, "ApproveDt", IIf(Val(arrParamString(21)) = 2, "recDt", "recAddDt"))
                strSql &= " And AssH." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                If Val(arrParamString(24)) = 2 Then         ' Since
                    strSql &= " And DateAdd(d, -1, AssH." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End If
            End If
            ' --- End - Period -------------------------

            ' --- Status -------------------------------
            If InStr("__01__02__", "_" & Format(Val(cboAssoType.SelectedValue), "00") & "_") > 0 And Val(arrParamString(25)) = 9 Then     ' Active (Having PO's or SR)
                strValue = IIf(Val(cboAssoType.SelectedValue) = 1, "CustomerID", "VendorID")
                strSql &= " And AssH.pRowID in (Select " & strValue & " From POHdr where POHDR." & strValue & " = AssH.pRowID  " & _
                    "   UNION Select " & strValue & " From SampleRqstHdr Where SampleRqstHdr." & strValue & " = AssH.pRowID ) "
            ElseIf Val(arrParamString(25)) > 10 Then
                strSql &= " And AssH.ApproveDt is " & IIf(Val(arrParamString(25)) = 12, "null", "not null") & " "
            ElseIf Val(arrParamString(25)) > 0 Then
                strSql &= " And AssH.recEnable " & IIf(Val(arrParamString(25)) = 5, " < 1 ", " > 0 ") & " "
            End If
            ' --- End - Status -------------------------

            ' --- Comments -----------------------------
            If Val(arrParamString(31)) > 0 Then
                strSql &= " And (Select Count(*) from Comment c1 " & _
                    "               Where c1.ContextType = '" & cboAssoType.SelectedValue & "' And c1.ContextID = AssH.pRowID "
                If Val(arrParamString(31)) = 1 Then
                    strSql &= "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                                Where cl1.CommentHdrID = c1.pRowID " & _
                    "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') "
                End If
                strSql &= " ) > 0 "
            End If
            ' --- End - Comments -----------------------

            ' --- Color Codes --------------------------
            If Val(arrParamString(32)) > 0 Then
                strSql &= " And AssH.ColorID = " & (Val(arrParamString(32)) - 1) & " "
            End If
            ' --- End - Color Codes --------------------

            ' --- Compliance ---------------------------
            If Val(cboAssoType.SelectedValue) = 2 And Val(arrParamString(33)) > 0 Then
                strSql &= " And ISNULL((Select Count(*) From ComplianceHeader mComp " & _
                    " Where mComp.ComplianceType = 1 " & _
                    "       And mComp.pRowID not in (Select vComp.ComplianceID From AssoComplianceHeader vComp " & _
                    "               Where vComp.ComplianceID = mComp.pRowID And vComp.VendorID=AssH.pRowID)),0) > 0 "
            End If
            ' --- End - Status -------------------------

            ' --- Quick Search -------------------------
            If Trim(TxtSearch.Value) <> "" Then
                strValue = Replace(TxtSearch.Value, "'", "''")
                strSql &= " And (AssH.DisplayName like '%" & strValue & "%' " & _
                   " Or AssH.Name like '%" & strValue & "%' " & _
                   " Or AssH.Abbrv like '%" & strValue & "%' " & _
                   " Or AssH.TradeName like '%" & strValue & "%' " & _
                   " Or AssH.IntroBy like '%" & strValue & "%' " & _
                   " Or ISNULL(GroupCompany.SubDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssoCategory.SubDescr,'') like '%" & strValue & "%' " & _
                   " " & _
                   " Or ISNULL(Currency.MainDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Currency.Abbrv,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(PriceTerm.MainDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(PriceTerm.Abbrv,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(PayTerm.MainDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(PayTerm.Abbrv,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ShipMode.MainDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ShipMode.Abbrv,'') like '%" & strValue & "%' " & _
                   " " & _
                   " Or ISNULL(Address.DisplayName,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.Name,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.Address,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.City,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.Zip,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.State,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(gdCountry.MainDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Zone.MainDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.CountryCode,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.PhoneNo1,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.PhoneNo2,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.PhoneNo3,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.Fax,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.Email,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(Address.WebURL,'') like '%" & strValue & "%' " & _
                   " " & _
                   "       ) "
            End If
            ' --- End - Quick Search -------------------

            ' --- Address Search -----------------------
            If Trim(arrParamString(42)) <> "" Then
                strValue = Replace(arrParamString(42), "'", "''")
                ' Search Address Table
                strSql &= " And AssH.pRowID in (Select AssAdd.AssoID From AssoAddress AssAdd " & _
                    " Left join gdCountry AddCountry on AddCountry.pGenRowID = AssAdd.CountryID " & _
                    " Left join GenMst AddZone on AddZone.GenID='205' And AddZone.pGenRowID = AssAdd.ZoneID " & _
                    " Where AssAdd.AssoID = AssH.pRowID "
                ' Search Specific Address Type
                If Val(arrParamString(26)) > 0 Then
                    strSql &= " and Convert(int,AssAdd.AddrType) = " & Trim(arrParamString(26)) & " "
                End If
                ' Search Fields
                strSql &= " And ( ISNULL(AssAdd.DisplayName,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.Name,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.Address,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.City,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.Zip,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.State,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AddCountry.MainDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AddZone.MainDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.CountryCode,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.PhoneNo1,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.PhoneNo2,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.PhoneNo3,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.Fax,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.Email,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssAdd.WebURL,'') like '%" & strValue & "%' " & _
                   " ) "
                strSql &= " ) "
            End If
            ' --- End - Address Search -----------------

            ' --- Contact Search -----------------------
            If Trim(arrParamString(43)) <> "" Then
                strValue = Replace(arrParamString(43), "'", "''")
                ' Search Address Table
                strSql &= " And AssH.pRowID in (Select AssCon.AssoID From AssoContact AssCon " & _
                    " Left join gdCountry ConCountry on ConCountry.pGenRowID = AssCon.CountryID " & _
                    " Left Join AssoAddress ConAdd on ConAdd.pRowID = AssCon.StationAtID " & _
                    " Left join gdCountry SACountry on SACountry.pGenRowID = ConAdd.CountryID " & _
                    " Left join GenMst SAZone on SAZone.GenID = '205' And SAZone.pGenRowID = ConAdd.ZoneID " & _
                    " Where AssCon.AssoID = AssH.pRowID "
                ' Search Specific Address Type
                If Val(arrParamString(27)) > 0 Then
                    strSql &= " and Convert(int,AssCon.ContType) = " & Trim(arrParamString(27)) & " "
                End If
                ' Search Contact Fields
                strSql &= " And ( ISNULL(AssCon.DisplayName,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.Name,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.Designation,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.DirectNo,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.DirectNo,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.Extension,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.MobileNo,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.ResiAddress,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.City,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.Zip,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.State,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConCountry.MainDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.CountryCode,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.PhoneNo1,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.PhoneNo2,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.PhoneNo3,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.Fax,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.Email,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.WebURL,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(AssCon.Remarks,'') like '%" & strValue & "%' "

                ' Search Stationed As Fields
                strSql &= " Or ISNULL(ConAdd.DisplayName,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.Name,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.Address,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.City,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.Zip,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.State,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(SACountry.MainDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(SAZone.MainDescr,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.CountryCode,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.PhoneNo1,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.PhoneNo2,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.PhoneNo3,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.Fax,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.Email,'') like '%" & strValue & "%' " & _
                   " Or ISNULL(ConAdd.WebURL,'') like '%" & strValue & "%' "
                strSql &= "         ) "
                strSql &= " ) "
            End If
            ' --- End - Contact Search -----------------

            ' --- Assorted Search ----------------------
            strSql &= AssortedSearch(Trim(arrParamString(44)), Trim(arrParamString(28)))
            strSql &= AssortedSearch(Trim(arrParamString(45)), Trim(arrParamString(29)))
            strSql &= AssortedSearch(Trim(arrParamString(46)), Trim(arrParamString(30)))
            ' --- End - Assorted Search ----------------

            ' --- Selection Criteria -------------------
            strSql &= FrontObject.GetMultiSelectionHelp("AssH.pRowID ", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp("gdCountry.pGenRowiD ", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp("Address.ZoneID ", Trim(arrParamString(83)))
            strSql &= FrontObject.GetMultiSelectionHelp("AssoCategory.pGenRowID ", Trim(arrParamString(84)))
            strSql &= FrontObject.GetMultiSelectionHelp("td.TeamID ", Trim(arrParamString(85)), "AssH.pRowID in (Select td.AssoID From vuwAssoDivision td " & _
                " Where td.AssoID = AssH.pRowID ##WHERE## ) ")
            ' --- End - Selection Criteria -------------
            ' =======================================================================================================
            strSql &= " Order By AssH.DisplayName"
            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)
            ' ------------------------------------------------------------------------------

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Function
        Private Function AssortedSearch(ByVal strSearchString As String, ByVal strSearchType As String) As String
            If Trim(strSearchString) = "" Then Return ""
            Dim strQryStr As String
            strSearchString = Replace(strSearchString, "'", "''")
            strQryStr = ""
            Select Case strSearchType
                Case "11"          ' Group Company
                    strQryStr &= " And ISNULL(GroupCompany.SubDescr,'') like '%" & strSearchString & "%' "
                Case "12"          ' Introduced by
                    strQryStr &= " And ISNULL(AssH.IntroBy,'') like '%" & strSearchString & "%' "
                Case "13"          ' Associate Category
                    strQryStr &= " And ISNULL(AssoCategory.SubDescr,'') like '%" & strSearchString & "%' "

                Case "31"          ' Product
                    strQryStr &= " And AssH.pRowID in (Select fk0.AssoID From AssoProduct fk0 " & _
                        " Left join GenMst fk1 On fk1.GenID='035' and fk1.pGenRowID = fk0.ProductID " & _
                        " where fk0.AssoID = AssH.pRowID " & _
                        " And ISNULL(fk1.MainDescr,'') like '%" & strSearchString & "%' )"
                Case "32"          ' Department
                    strQryStr &= " And AssH.pRowID in (Select fk0.AssoID From AssoDepartment fk0 " & _
                        " Left join GenMst fk1 On fk1.GenID='315' and fk1.pGenRowID = fk0.DeptID " & _
                        " where fk0.AssoID = AssH.pRowID " & _
                        " And ISNULL(fk1.MainDescr,'') like '%" & strSearchString & "%' )"

                Case "21"          ' Currency
                    strQryStr &= " And ISNULL(Currency.MainDescr,'') like '%" & strSearchString & "%' " & _
                        " Or ISNULL(Currency.Abbrv,'') like '%" & strSearchString & "%' "
                Case "22"          ' Price Terms
                    strQryStr &= " And ISNULL(PriceTerm.MainDescr,'') like '%" & strSearchString & "%' " & _
                        " Or ISNULL(PriceTerm.Abbrv,'') like '%" & strSearchString & "%' "
                Case "23"          ' Payment Terms
                    strQryStr &= " And ISNULL(PayTerm.MainDescr,'') like '%" & strSearchString & "%' " & _
                        " Or ISNULL(PayTerm.Abbrv,'') like '%" & strSearchString & "%' "
                Case "24"          ' Ship Via
                    strQryStr &= " And ISNULL(ShipMode.MainDescr,'') like '%" & strSearchString & "%' " & _
                        " Or ISNULL(ShipMode.Abbrv,'') like '%" & strSearchString & "%' "

                Case "71"          ' Year of Establishment
                    strQryStr &= " And ISNULL(AssH.EstYear,'') like '%" & strSearchString & "%' "
                Case "72"          ' Year of Turnover
                    strQryStr &= " And ISNULL(AssH.TurnoverYear,'') like '%" & strSearchString & "%' "
                Case "73"          ' Turnover in US $
                    strQryStr &= " And ISNULL(AssH.DollarTurnover,'') like '%" & strSearchString & "%' "
                Case "74"          ' Turnover in Rs.
                    strQryStr &= " And ISNULL(AssH.RsTurnOver,'') like '%" & strSearchString & "%' "
                Case "75"          ' Main Client(s)
                    strQryStr &= " And AssH.pRowID in (Select fk0.AssoID From AssoVendorDetails fk0 " & _
                        " Where fk0.AssoID = AssH.pRowID " & _
                        "       And ISNULL(fk0.ClientName,'') like '%" & strSearchString & "%' )"

                Case Else       ' UDP
                    strQryStr &= " And AssH.pRowID in (Select UDP.ContextID From UDPs UDP " & _
                        " where UDP.ContextID = AssH.pRowID " & _
                        "       And UDP.UDPID = '" & strSearchType & "' " & _
                        "       And UDP.UDPValue like '%" & strSearchString & "%' )"
            End Select
            Return strQryStr
        End Function
        Public Sub FillGrid()

            If IsNothing(dtDtl) Then Exit Sub

            Dim blnColorCode, blnMerge, blnDelete, blnEnable, blnDisable As Boolean
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021", cboAssoType.SelectedItem.Value)
            blnEnable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026", cboAssoType.SelectedItem.Value)
            blnDisable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "027", cboAssoType.SelectedItem.Value)

            blnColorCode = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0
            blnMerge = (Val(cboAssoType.SelectedItem.Value) = 2) AndAlso CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018", cboAssoType.SelectedItem.Value)
            '' ======== Put Column Header ================================================
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' Name, Group, Category
            Response.Write("<td colspan='" & (3 + IIf(blnColorCode, 1, 0) + IIf(blnMerge, 1, 0)) & "' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questions Bold XXSmall' align='center' valign='middle'>Name</td>")
            Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Group</td>")
            Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Category</td>")

            If CommonFxn.User.UserPreferences.Item("AssoView" & cboAssoType.SelectedItem.Value) = 1 Then    ' Contact View
                ' Contact Person Name, Office (Stationed At), Residential Address  
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Contact Person</td>")
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Office (Stationed At)</td>")
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Residential Address</td>")

                ' Dates
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Date(s)</td>")

                ' Direct Phone, Mobile
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Direct Phone</td>")
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Mobile</td>")
            Else
                If CommonFxn.User.UserPreferences.Item("AssoView" & cboAssoType.SelectedItem.Value) = 2 Then    ' Address View
                    ' Office Name, Address
                    Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Office</td>")
                    Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Address</td>")
                Else
                    ' City, State
                    Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>City</td>")
                    Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>State</td>")
                End If
                ' Zone, Country
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Zone</td>")
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Country</td>")
                ' Phone, Fax,GST
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Phone</td>")
                'Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Fax</td>")
                Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>GST</td>")
            End If

            ' Email, Web
            Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Email</td>")
            Response.Write("<td class='silver BorderRightWhite BorderTopSilver Bold XXSmall' align='center' valign='middle'>Web</td>")

            '  Remove
            If (blnDelete Or blnEnable Or blnDisable) Then
                Response.Write("<td class='silver BorderRightSilver BorderTopSilver Bold XXSmall' align='center' valign='middle'>&nbsp;Select&nbsp;")
                If dtDtl.Rows.Count > 1 Then
                    Response.Write("<br /><input type='checkbox' id='chkSelectAll' name='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
                   End If
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '' ===========================================================================

            Dim intLoop, intStartRow, intNestedRows, intNestedLoop, intRecordEnable, iCheckbox As Integer
            Dim iEnabled, iDisabled As Integer
            Dim intIncr, intEnable, intDisable, intAllCommentCount, intUnreadCommentCount As Integer
            Dim strQry, strAnchorString, strAnchorStringDtl, strValue, strValue1, strValue2, sContext As String
            Dim dtAddDtl As DataTable

            '' ======== Put Details ======================================================
            iCheckbox = 0
            intStartRow = (intSelectedPage * intPageSize)
            For intLoop = intStartRow To dtDtl.Rows.Count - 1
                If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                ' --- Load Addresses -----------------------------------------------------
                dtAddDtl = Nothing
                If CommonFxn.User.UserPreferences.Item("AssoView" & cboAssoType.SelectedItem.Value) = 1 Then        ' Contact View
                    strQry = " Select Asd.pRowID, Asd.ContType, ISNULL(sys.SubDescr,'') As ContactType, asd.recEnable, " & _
                        " Asd.Name, Asd.DisplayName, Asd.Designation, " & _
                        " asd.StationAt, asd.DirectNo, asd.Extension, asd.MobileNo, Asd.Email, Asd.WebURL, " & _
                        " Asd.DateOfBirth, Asd.DateOfAnniv, " & _
                        " Asd.ResiAddress As Address, Asd.City, Asd.Zip, Asd.State, " & _
                        " ISNULL(Asd.CountryID,'') As CountryID, ISNULL(gdCountry.MainDescr,'') as CountryName, " & _
                        " Asd.PhoneNo1, Asd.PhoneNo2, Asd.PhoneNo3, Asd.Fax, " & _
                        " ISNULL(Asd.CountryCode,'') As CountryCode, ISNULL(Asd.CityCode,'') as Citycode, " & _
                        " " & _
                        " ISNULL(AssoAddress.DisplayName,'') as OfficeName, Isnull(AssoAddress.Address,'') as OfficeAddress," & _
                        " ISNULL(AssoAddress.City,'') as OfficeCity, ISNULL(AssoAddress.State,'') as OfficeState, " & _
                        " ISNULL(AssoAddress.Zip,'') as OfficeZIP, ISNULL(gdco.MainDescr,'') as OfficeCountryName, " & _
                        " ISNULL(AssoAddress.CountryCode,'') As OfficeCountryCode, ISNULL(AssoAddress.CityCode,'') as OfficeCitycode, " & _
                        " ISNULL(AssoAddress.PhoneNo1,'') as OfficePhoneNo1, ISNULL(AssoAddress.PhoneNo2,'') as OfficePhoneNo2, " & _
                        " ISNULL(AssoAddress.PhoneNo3,'') as OfficePhoneNo3, ISNULL(AssoAddress.Fax,'') as OfficeFax, " & _
                        " ISNULL(AssoAddress.Email,'') as OfficeEmail, ISNULL(AssoAddress.WebURL,'') as OfficeWebURL " & _
                        " From AssoContact asd " & _
                        " Left outer join gdCountry gdCountry On Asd.CountryID = gdCountry.pGenRowID " & _
                        " Left join AssoAddress AssoAddress on AssoAddress.pRowID=asd.StationatID " & _
                        " Left join gdCountry gdco on gdco.pGenRowid= AssoAddress.CountryID " & _
                        " Left join GenMst Zone on Asd.ZoneID = Zone.pGenRowID  and Zone.GenID = '205' " & _
                        " Left Join sysData22 sys on sys.GenID ='34' and sys.MainID = Asd.AssoMainID And sys.SubID = Asd.ContType " & _
                        " Where Asd.AssoID = '" & dtDtl.Rows(intLoop).Item("pRowID") & "' "
                    If Trim(CommonFxn.User.ContactID) <> "" Then strQry &= " And asd.pRowID='" & CommonFxn.User.ContactID & "' "
                    strQry &= " Order By asd.ContType, asd.pRowID "
                    Dataset = CommonFxn.GetData(strQry)
                    dtAddDtl = Dataset.Tables(0)
                ElseIf CommonFxn.User.UserPreferences.Item("AssoView" & cboAssoType.SelectedItem.Value) = 2 Then    ' Address View
                    strQry = " Select Asd.pRowID, Asd.AddrType, ISNULL(sys.SubDescr,'') As AddressType, Asd.recEnable, " & _
                        " Asd.Name, Asd.DisplayName, Asd.Email, Asd.WebURL, " & _
                        " Asd.Address, Asd.City, Asd.Zip, Asd.State, " & _
                        " Asd.PhoneNo1, Asd.PhoneNo2, Asd.PhoneNo3, Asd.Fax, " & _
                        " ISNULL(Asd.ZoneID,'') As ZoneID, ISNULL(Zone.MainDescr,'') as Zone, " & _
                        " ISNULL(Asd.CountryID,'') As CountryID, ISNULL(gdCountry.MainDescr,'') as CountryName, " & _
                        " isnull(asd.CountryCode,'') as CountryCode, ISNULL(Asd.CityCode,'') as CityCode " & _
                        " From AssoAddress asd " & _
                        " Left Join sysData22 sys on sys.GenID ='33' and sys.MainID = Asd.AssoMainID And sys.SubID = Asd.AddrType " & _
                        " Left join gdCountry gdCountry On Asd.CountryID = gdCountry.pGenRowID " & _
                        " Left join GenMst Zone on Asd.ZoneID = Zone.pGenRowID  and Zone.GenID = '205' " & _
                        " Where Asd.AssoID = '" & dtDtl.Rows(intLoop).Item("pRowID") & "' " & _
                        " Order By asd.AddrType, asd.pRowID "
                    Dataset = CommonFxn.GetData(strQry)
                    dtAddDtl = Dataset.Tables(0)
                End If
                intNestedRows = 1
                If Not IsNothing(dtAddDtl) Then If dtAddDtl.Rows.Count > 1 Then intNestedRows = Math.Max(dtAddDtl.Rows.Count, 1)
                ' ------------------------------------------------------------------------

                ' --- Set Variables ------------------------------------------------------
                strAnchorString = "javascript:Detail(" & Chr(34) & dtDtl.Rows(intLoop).Item("pRowID") & Chr(34) & ",2)"
                ' ------------------------------------------------------------------------

                For intNestedLoop = 0 To intNestedRows - 1

                    Response.Write("<tr>")

                    If intNestedLoop = 0 Then

                        ' Color Code
                        If blnColorCode Then
                            strValue = IIf(Val(dtDtl.Rows(intLoop).Item("ColorID")) = 2, "green", IIf(Val(dtDtl.Rows(intLoop).Item("ColorID")) = 1, "yellow", "red"))
                            Response.Write("<td nowrap align='center' valign='top' rowspan='" & intNestedRows & "' class='BorderLeft BorderRight BorderBottom'>")
                            Response.Write("<span style='Font-size: 6px; background-color:" & strValue & "' >&nbsp;&nbsp;</span>")
                            Response.Write("</td>")
                        End If

                        sContext = cboAssoType.SelectedItem.Text & ": " & Trim(dtDtl.Rows(intLoop).Item("DisplayName"))
                        sContext = FrontObject.FixURL(sContext, False)

                        ' Merge Vendor
                        If blnMerge Then
                            strValue = "javascript:jsMergeAssociateData(" & Chr(34) & Trim(dtDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(intLoop).Item("DisplayName")) & Chr(34) & ")"
                            intAllCommentCount = 0 : intUnreadCommentCount = 0
                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_merge.png"
                            strValue2 = "Merge Vendor"
                            Response.Write("<td nowrap align='center' valign='top' rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                            Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                            Response.Write("</td>")
                        End If

                        sContext = cboAssoType.SelectedItem.Text & ": " & Trim(dtDtl.Rows(intLoop).Item("DisplayName"))
                        sContext = FrontObject.FixURL(sContext, False)

                        ' Comment Icon
                        strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & "," & Chr(34) & cboAssoType.SelectedItem.Value & Chr(34) & "," & Chr(34) & sContext & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
                        intAllCommentCount = 0 : intUnreadCommentCount = 0
                        strValue1 = POFxn.GetCommentIcon(cboAssoType.SelectedItem.Value, Trim(dtDtl.Rows(intLoop).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                        strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                        Response.Write("<td nowrap align='center' valign='top' rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                        Response.Write("</td>")

                        ' Enclosures
                        strValue = strAnchorString
                        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"
                        If dtDtl.Rows(intLoop).Item("EnclCount") > 0 Then
                            strValue1 &= "icon_saveall.gif"
                        Else
                            strValue1 &= "icon_saveallempty.gif"
                        End If
                        Response.Write("<td nowrap align='center' valign='top' rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<img style='CURSOR: pointer' alt='" & Format(dtDtl.Rows(intLoop).Item("EnclCount"), "0") & " Enclosure(s)' src='" & strValue1 & "' onclick='" & strValue & "'>")
                        Response.Write("</td>")

                        ' Display Name
                        Response.Write("<td align=left valign=top rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & dtDtl.Rows(intLoop).Item("DisplayName") & "</a>&nbsp;</td>")

                        ' Group Name
                        Response.Write("<td align=left valign=top rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & dtDtl.Rows(intLoop).Item("Group_Company") & "</a>&nbsp;</td>")

                        ' Category
                        Response.Write("<td align=left valign=top rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & dtDtl.Rows(intLoop).Item("AssoCategory") & "</a>&nbsp;</td>")
                    End If

                    If CommonFxn.User.UserPreferences.Item("AssoView" & cboAssoType.SelectedItem.Value) = 1 Then        ' Contact View

                        strAnchorStringDtl = "" : intRecordEnable = 1
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strAnchorStringDtl = "href='OpenFormParamEx(" & Chr(34) & "ContactDetail.aspx" & Chr(34) & ", " & Chr(34) & "GenTypeId=" & strGenTypeID & "&OptionID=" & strOptionID & "&AssoType=" & cboAssoType.SelectedItem.Value & "&AssoID=" & dtDtl.Rows(intLoop).Item("pRowID") & "&Param=&AssociateTypeID=" & cboAssoType.SelectedItem.Value & "&AddrType=" & dtAddDtl.Rows(intNestedLoop).Item("ContType") & "&Mode=&pRowID=" & dtAddDtl.Rows(intNestedLoop).Item("pRowID") & "&NumVal=" & Chr(34) & ", " & Chr(34) & "_blank" & Chr(34) & "," & Chr(34) & "toolbars=no, scrollbars, status, width=720, height=300" & Chr(34) & "," & Chr(34) & Chr(34) & ")'"
                            intRecordEnable = dtAddDtl.Rows(intNestedLoop).Item("recEnable")
                        End If

                        ' Contact Name
                        strValue = "" : strValue1 = "" : strValue2 = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = dtAddDtl.Rows(intNestedLoop).Item("DisplayName")
                            strValue1 = dtAddDtl.Rows(intNestedLoop).Item("Designation")
                            strValue2 = dtAddDtl.Rows(intNestedLoop).Item("ContactType")
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">")
                        If Trim(strValue2) <> "" Then Response.Write("" & Trim(strValue2) & ": &nbsp;")
                        Response.Write(Trim(strValue))
                        If Trim(strValue1) <> "" Then Response.Write(" (" & Trim(strValue1) & ") ")
                        Response.Write("</a>&nbsp;</td>")

                        ' Office Address
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = dtAddDtl.Rows(intNestedLoop).Item("OfficeName")

                            ' Address
                            strValue2 = BuildAddressString(dtAddDtl.Rows(intNestedLoop), "Office")
                            strValue &= IIf(strValue <> "" And strValue2 <> "", "<br />", "") & strValue2

                            ' Phone
                            strValue2 = BuildPhoneString(dtAddDtl.Rows(intNestedLoop), "Office")
                            strValue &= IIf(strValue <> "" And strValue2 <> "", "<br />", "")
                            strValue &= IIf(strValue2 <> "", "Phone: ", "") & strValue2

                            ' Fax
                            strValue2 = Trim(dtAddDtl.Rows(intNestedLoop).Item("OfficeFax"))
                            strValue &= IIf(strValue <> "" And strValue2 <> "", "<br />", "")
                            strValue &= IIf(strValue2 <> "", "Fax: ", "") & strValue2

                            ' Email
                            strValue2 = Trim(dtAddDtl.Rows(intNestedLoop).Item("OfficeEmail"))
                            strValue &= IIf(strValue <> "" And strValue2 <> "", "<br />", "")
                            strValue &= IIf(strValue2 <> "", "Email: ", "") & strValue2

                            ' WebURL
                            strValue2 = Trim(dtAddDtl.Rows(intNestedLoop).Item("OfficeWebURL"))
                            strValue &= IIf(strValue <> "" And strValue2 <> "", "<br />", "")
                            strValue &= IIf(strValue2 <> "", "Web: ", "") & strValue2
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Residential Address
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            ' Address
                            strValue = BuildAddressString(dtAddDtl.Rows(intNestedLoop))

                            ' Phone
                            strValue2 = BuildPhoneString(dtAddDtl.Rows(intNestedLoop))
                            strValue &= IIf(strValue <> "" And strValue2 <> "", "<br />", "")
                            strValue &= IIf(strValue2 <> "", "Phone: ", "") & strValue2

                            ' Fax
                            strValue2 = Trim(dtAddDtl.Rows(intNestedLoop).Item("Fax"))
                            strValue &= IIf(strValue <> "" And strValue2 <> "", "<br />", "")
                            strValue &= IIf(strValue2 <> "", "Fax: ", "") & strValue2
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Dates
                        strValue = "" : strValue2 = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            If Not IsDBNull(dtAddDtl.Rows(intNestedLoop).Item("DateOfBirth")) Then
                                strValue = "DOB: " & Format(dtAddDtl.Rows(intNestedLoop).Item("DateOfBirth"), "d-MMM")
                            End If
                            If Not IsDBNull(dtAddDtl.Rows(intNestedLoop).Item("DateOfAnniv")) Then
                                strValue2 = "Annv. " & Format(dtAddDtl.Rows(intNestedLoop).Item("DateOfAnniv"), "d-MMM")
                            End If
                            strValue &= IIf(strValue <> "" And strValue2 <> "", "<br />", "") & strValue2
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Direct No.
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = Trim(dtAddDtl.Rows(intNestedLoop).Item("DirectNo"))
                            If Trim(dtAddDtl.Rows(intNestedLoop).Item("Extension")) <> "" Then strValue &= IIf(Trim(strValue) <> "", "-", "") & "x" & Trim(dtAddDtl.Rows(intNestedLoop).Item("Extension"))
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Mobile
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = dtAddDtl.Rows(intNestedLoop).Item("MobileNo")
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Email
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = dtAddDtl.Rows(intNestedLoop).Item("Email")
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' WebURL
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = dtAddDtl.Rows(intNestedLoop).Item("WebURL")
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                    ElseIf CommonFxn.User.UserPreferences.Item("AssoView" & cboAssoType.SelectedItem.Value) = 2 Then    ' Address View

                        strAnchorStringDtl = "" : intRecordEnable = 1
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strAnchorStringDtl = "href='OpenFormParamEx(" & Chr(34) & "AddressDetail.aspx" & Chr(34) & ", " & Chr(34) & "GenTypeId=" & strGenTypeID & "&OptionID=" & strOptionID & "&AssoType=" & cboAssoType.SelectedItem.Value & "&AssoID=" & dtDtl.Rows(intLoop).Item("pRowID") & "&Param=&AssociateTypeID=" & cboAssoType.SelectedItem.Value & "&AddrType=" & dtAddDtl.Rows(intNestedLoop).Item("AddrType") & "&Mode=&pRowID=" & dtAddDtl.Rows(intNestedLoop).Item("pRowID") & "&NumVal=" & Chr(34) & ", " & Chr(34) & "_blank" & Chr(34) & "," & Chr(34) & "toolbars=no, scrollbars, status, width=720, height=300" & Chr(34) & "," & Chr(34) & Chr(34) & ")'"
                            intRecordEnable = dtAddDtl.Rows(intNestedLoop).Item("recEnable")
                        End If

                        ' Office Name
                        strValue = "" : strValue2 = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = dtAddDtl.Rows(intNestedLoop).Item("DisplayName")
                            strValue2 = dtAddDtl.Rows(intNestedLoop).Item("AddressType")
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">")
                        If Trim(strValue2) <> "" Then Response.Write("" & Trim(strValue2) & ": &nbsp;")
                        Response.Write(Trim(strValue))
                        Response.Write("</a>&nbsp;</td>")

                        ' Address
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = BuildAddressString(dtAddDtl.Rows(intNestedLoop))
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Zone
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = dtAddDtl.Rows(intNestedLoop).Item("Zone")
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Country
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = dtAddDtl.Rows(intNestedLoop).Item("CountryName")
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Phone
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = BuildPhoneString(dtAddDtl.Rows(intNestedLoop))
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Fax
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = dtAddDtl.Rows(intNestedLoop).Item("Fax")
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Email
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = dtAddDtl.Rows(intNestedLoop).Item("Email")
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                        ' WebURL
                        strValue = ""
                        If intNestedLoop < dtAddDtl.Rows.Count Then
                            strValue = dtAddDtl.Rows(intNestedLoop).Item("WebURL")
                        End If
                        Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(intRecordEnable = 1, "", "style='TEXT-DECORATION: line-through'") & " " & strAnchorStringDtl & ">" & Trim(strValue) & "</a>&nbsp;</td>")

                    ElseIf intNestedLoop = 0 Then                                                                       ' Consolidated View
                        ' City
                        Response.Write("<td align=left valign=top rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & dtDtl.Rows(intLoop).Item("City") & "</a>&nbsp;</td>")

                        ' State
                        Response.Write("<td align=left valign=top rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & dtDtl.Rows(intLoop).Item("State") & "</a>&nbsp;</td>")

                        ' Zone
                        Response.Write("<td align=left valign=top rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & dtDtl.Rows(intLoop).Item("Zone") & "</a>&nbsp;</td>")

                        ' Country
                        Response.Write("<td align=left valign=top rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & dtDtl.Rows(intLoop).Item("CountryName") & "</a>&nbsp;</td>")

                        ' Phone
                        strValue = BuildPhoneString(dtDtl.Rows(intLoop))
                        Response.Write("<td align=left valign=top rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;</td>")

                        ' Fax
                        Response.Write("<td align=left valign=top rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & dtDtl.Rows(intLoop).Item("Fax") & "</a>&nbsp;</td>")

                        ' Email
                        Response.Write("<td align=left valign=top rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & dtDtl.Rows(intLoop).Item("Email") & "</a>&nbsp;</td>")

                        ' WebURL
                        Response.Write("<td align=left valign=top rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & dtDtl.Rows(intLoop).Item("WebURL") & "</a>&nbsp;</td>")
                    End If

                    ' Remove Checkbox
                    If intNestedLoop = 0 Then
                        If (blnDelete Or blnEnable Or blnDisable) Then
                            Response.Write("<td align=center valign='top' rowspan='" & intNestedRows & "' class='BorderRight BorderBottom'>")
                            Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & dtDtl.Rows(intLoop).Item("pRowID") & "|" & Replace(dtDtl.Rows(intLoop).Item("DisplayName"), "'", "&#39;") & "'>")
                            iCheckbox += 1
                        Else : strValue = "&nbsp;"
                            'End If
                            'Response.Write("" & strValue & "</td>")

                            'Response.Write("</tr>")

                            Response.Write("</td>")
                        End If
                    End If

                    Response.Write("</tr>")

                Next

           

                '----------------------------------------------------

                ' Short Name
                'response.write("<td align=left valign=top class='BorderRight BorderBottom'>")
                '	response.write("&nbsp;<a class='questions' href='" & strAnchorString & "'>" & dtDtl.rows(intLoop).Item("abbrv") & "&nbsp;</A></td>")

                ' Address
                'response.write("<td align=left colspan='3' valign=top  class='BorderRight BorderBottom'>")
                '	strValue = Trim(Replace(dtDtl.Rows(intLoop).item("Address"),Chr(13),"<br>")) 
                '	strValue2 = Trim(dtDtl.Rows(intLoop).item("City"))
                '	strValue2 &= Iif(strValue2 <> "" And Trim(dtDtl.Rows(intLoop).item("Zip")) <> "", "&nbsp;-&nbsp;","")
                '	strValue2 &= Trim(dtDtl.Rows(intLoop).item("Zip"))
                '	strValue &=  Iif(strValue <> "" And strValue2 <> "","<br>","")
                '	strValue &= strValue2
                '	strValue2 = Trim(dtDtl.Rows(intLoop).item("State"))
                '	strValue2 &= Iif(strValue2 <> "" And Trim(dtDtl.Rows(intLoop).item("Country")) <> "", ",&nbsp;","")
                '	strValue2 &= Trim(dtDtl.Rows(intLoop).item("Country"))
                '	strValue &=  Iif(strValue <> "" And strValue2 <> "","<br>","")
                '	strValue &= strValue2
                '	response.write("<a class='questions XXSmall' " & Iif(dtDtl.Rows(intLoop).Item("recEnable")=1,"","style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>&nbsp;" & strValue & "</a>&nbsp;</td>")
                ' ''Response.Write("<td align=left valign=top  class='BorderRight BorderBottom'>")
                ' ''Response.Write("<a class='questions XXSmall' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>&nbsp;" & dtDtl.Rows(intLoop).Item("City") & "</a>&nbsp;</td>")
                ' ''Response.Write("<td align=left valign=top  class='BorderRight BorderBottom'>")
                ' ''Response.Write("<a class='questions XXSmall' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>&nbsp;" & dtDtl.Rows(intLoop).Item("State") & "</a>&nbsp;</td>")
                ' ''Response.Write("<td align=left valign=top  class='BorderRight BorderBottom'>")
                ' ''Response.Write("<a class='questions XXSmall' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>&nbsp;" & dtDtl.Rows(intLoop).Item("Country") & "</a>&nbsp;</td>")

                '' '' Phone
                ' ''Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                ' ''strValue = ""
                ' ''strValue2 = IIf(Trim(dtDtl.Rows(intLoop).Item("CountryCode")) = "", "", IIf(Trim(dtDtl.Rows(intLoop).Item("Phoneno1")) <> "" Or Trim(dtDtl.Rows(intLoop).Item("Phoneno2")) <> "" Or Trim(dtDtl.Rows(intLoop).Item("Phoneno3")) <> "" Or Trim(dtDtl.Rows(intLoop).Item("CityCode")) <> "", Trim(dtDtl.Rows(intLoop).Item("CountryCode")) & "-", Trim(dtDtl.Rows(intLoop).Item("CountryCode")))) & IIf(Trim(dtDtl.Rows(intLoop).Item("CityCode")) = "", "", IIf(Trim(dtDtl.Rows(intLoop).Item("Phoneno1")) <> "" Or Trim(dtDtl.Rows(intLoop).Item("Phoneno2")) <> "" Or Trim(dtDtl.Rows(intLoop).Item("Phoneno3")) <> "", Trim(dtDtl.Rows(intLoop).Item("CityCode")) & "-", Trim(dtDtl.Rows(intLoop).Item("CityCode"))))
                ' ''strValue2 &= Trim(dtDtl.Rows(intLoop).Item("Phoneno1"))
                ' ''strValue2 &= IIf(strValue2 <> "" And Trim(dtDtl.Rows(intLoop).Item("Phoneno2")) <> "", "&nbsp;/&nbsp;", "")
                ' ''strValue2 &= Trim(dtDtl.Rows(intLoop).Item("Phoneno2"))
                ' ''strValue2 &= IIf(strValue2 <> "" And Trim(dtDtl.Rows(intLoop).Item("Phoneno3")) <> "", "&nbsp;/&nbsp;", "")
                ' ''strValue2 &= Trim(dtDtl.Rows(intLoop).Item("Phoneno3"))
                ' ''strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                '' ''strValue &= Iif(Trim(strValue2)="","","Phone: ") & strValue2
                ' ''strValue &= strValue2

                '' ''strValue2 = Trim(dtDtl.Rows(intLoop).item("Fax"))
                '' ''strValue &=  Iif(strValue <> "" And strValue2 <> "","<br>","")
                '' ''strValue &= Iif(Trim(strValue2)="","","Fax: ") & strValue2

                ' ''Response.Write("<a class='questions XXSmall' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>&nbsp;" & strValue & "</a>&nbsp;</td>")

                '' '' Email
                ' ''Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                '' ''strValue = ""
                '' ''strValue2 = Trim(dtDtl.Rows(intLoop).item("Email"))
                '' ''strValue &= Iif(Trim(strValue2)="","","Email: ") & strValue2

                '' ''strValue2 = Trim(dtDtl.Rows(intLoop).item("WebUrl"))
                '' ''strValue &=  Iif(strValue <> "" And strValue2 <> "","<br>","")
                '' ''strValue &= Iif(Trim(strValue2)="","","Web: ") & strValue2
                ' ''strValue = Trim(dtDtl.Rows(intLoop).Item("Email"))
                ' ''Response.Write("<a class='questions XXSmall' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>&nbsp;" & strValue & "</a>&nbsp;</td>")

                '' '' Web URL	
                ' ''Response.Write("<td align=left valign=top class='BorderRight BorderBottom'>")
                ' ''Response.Write("<a class='questions XXSmall' " & IIf(dtDtl.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>&nbsp;" & Trim(dtDtl.Rows(intLoop).Item("WebUrl")) & "</a>&nbsp;")
                ' ''Response.Write("</td>")


                intIncr += 1
                If dtDtl.Rows(intLoop).Item("recEnable") = 1 Then intEnable += 1
                If dtDtl.Rows(intLoop).Item("recEnable") <> 1 Then intDisable += 1

                If dtDtl.Rows(intLoop).Item("recEnable") = 1 Then iEnabled += 1
                If dtDtl.Rows(intLoop).Item("recEnable") <> 1 Then iDisabled += 1
            Next

            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='16' align='right' valign='middle' class='BorderTopSilver questext2'>")
            If blnEnable And iDisabled > 0 Then
                Response.Write("<input type='button' id='btnEnableJS' name='btnEnableJS' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(2,'Enable')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDisable And iEnabled > 0 Then
                Response.Write("<input type='button' id='btnDisableJS' name='btnDisableJS' value='Disable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(1,'Disable')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDelete And intLoop > 0 Then
                Response.Write("<input type='button' id='btnRemoveJS' name='btnRemoveJS' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete')" & Chr(34) & "; />&nbsp;")
            End If
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------


            '--------------------------------------------------------------------------------------------------
            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (13 + IIf(blnColorCode, 1, 0) + IIf(blnDelete Or blnEnable Or blnDisable, 1, 0)) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Private Function BuildAddressString(ByVal dtAddr As DataRow, Optional ByVal Prefix As String = "") As String
            Dim strAddrValue, strAddrValue2 As String

            strAddrValue = Trim(Replace(dtAddr.Item(Prefix & "Address"), Chr(13), "<br>"))

            strAddrValue2 = Trim(dtAddr.Item(Prefix & "City"))
            strAddrValue2 &= IIf(strAddrValue2 <> "" And Trim(dtAddr.Item(Prefix & "Zip")) <> "", "&nbsp;-&nbsp;", "")
            strAddrValue2 &= Trim(dtAddr.Item(Prefix & "Zip"))
            strAddrValue &= IIf(strAddrValue <> "" And strAddrValue2 <> "", "<br>", "") & strAddrValue2

            strAddrValue2 = Trim(dtAddr.Item(Prefix & "State"))
            strAddrValue2 &= IIf(strAddrValue2 <> "" And Trim(dtAddr.Item(Prefix & "CountryName")) <> "", ",&nbsp;", "")
            strAddrValue2 &= Trim(dtAddr.Item(Prefix & "CountryName"))

            strAddrValue &= IIf(strAddrValue <> "" And strAddrValue2 <> "", "<br>", "") & strAddrValue2
            Return strAddrValue
        End Function
        Private Function BuildPhoneString(ByVal drPhone As DataRow, Optional ByVal Prefix As String = "") As String
            Dim strPhoneValue As String
            strPhoneValue = Trim(drPhone.Item(Prefix & "CountryCode"))
            If Trim(drPhone.Item(Prefix & "CityCode")) <> "" Then strPhoneValue &= IIf(Trim(strPhoneValue) <> "", "-", "") & Trim(drPhone.Item(Prefix & "CityCode"))
            If Trim(drPhone.Item(Prefix & "PhoneNo1")) <> "" Then strPhoneValue &= IIf(Trim(strPhoneValue) <> "", "-", "") & Trim(drPhone.Item(Prefix & "PhoneNo1"))
            If Trim(drPhone.Item(Prefix & "PhoneNo2")) <> "" Then strPhoneValue &= IIf(Trim(strPhoneValue) <> "", "&nbsp;/&nbsp;", "") & Trim(drPhone.Item(Prefix & "Phoneno2"))
            If Trim(drPhone.Item(Prefix & "PhoneNo3")) <> "" Then strPhoneValue &= IIf(Trim(strPhoneValue) <> "", "&nbsp;/&nbsp;", "") & Trim(drPhone.Item(Prefix & "Phoneno3"))
            Return strPhoneValue
        End Function
#End Region

#Region " Merge Supplier "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function MergeAssociateData(ByVal sVendorFrom As String, ByVal sVendorTo As String) As String
            Dim sQry As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            sQry = " Exec AssociateMerge_Vendor" & _
                " @VendorFrom = '" & Replace(Trim(sVendorFrom), "'", "''") & "', " & _
                " @VendorTo = '" & Replace(Trim(sVendorTo), "'", "''") & "', " & _
                " @Action = 1 "
            If CommonFxn.ExecuteQuery(sQry) < 0 Then Return "Couldn't move the data."

            Return "All data is transferred successfully."
        End Function
#End Region


#Region " Delete, Disable, Enable "

        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone, intCounter As Int16
            Dim strQry, arrCheck(), arrChk(), strFilePath As String
            iAction = 0

            iAction = (Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then
                    If intJobDone >= 0 Then
                        intJobDone = IIf(CommonFxn.CheckForeignKey("AssoHeader", strAssoType, arrChk(0)), -1, 0)
                    End If
                    '-----------------------Deletion of Associate -----------------------
                    'Team Associate 
                    If intJobDone >= 0 Then
                        strQry = "Delete from TeamAssociate where AssoID = '" & arrChk(0) & "' and AssoMainID = '" & cboAssoType.SelectedItem.Value & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "TeamAssociate")
                    End If

                    If cboAssoType.SelectedItem.Value = "01" Then
                        'AssoDepartment
                        If intJobDone >= 0 Then
                            strQry = "Delete from AssoDepartment where AssoID = '" & arrChk(0) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "AssoDepartment")
                        End If

                    ElseIf cboAssoType.SelectedItem.Value = "02" Then
                        'AssoVendorDetails
                        If intJobDone >= 0 Then
                            strQry = "Delete from AssoVendorDetails where AssoID = '" & arrChk(0) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "AssoVendorDetails")
                        End If

                    End If

                    'AssoProduct
                    If intJobDone >= 0 Then
                        strQry = "Delete from AssoProduct where AssoID = '" & arrChk(0) & "' and AssoMainID = '" & cboAssoType.SelectedItem.Value & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "AssoProduct")
                    End If
                    'AssoContact
                    If intJobDone >= 0 Then
                        strQry = "Delete from AssoContact where AssoID = '" & arrChk(0) & "' and AssoMainID = '" & cboAssoType.SelectedItem.Value & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "AssoContact")
                    End If

                    'AssoAddress
                    If intJobDone >= 0 Then
                        strQry = "Delete from AssoAddress where AssoID = '" & arrChk(0) & "'and AssoMainID = '" & cboAssoType.SelectedItem.Value & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "AssoAddress")
                    End If

                    'Comment
                    strQry = "Select pRowID, Attachment from Comment Where ContextID='" & arrChk(0) & "' and ContextType = '" & cboAssoType.SelectedItem.Value & "'"
                    Dataset = CommonFxn.GetData(strQry)

                    If Dataset.Tables(0).Rows.Count > 0 Then
                        For intCounter = 0 To Dataset.Tables(0).Rows.Count - 1
                            strQry = "Delete from CommentLog Where CommentHdrID = '" & Dataset.Tables(0).Rows(intCounter).Item("pRowID") & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry, Dataset.Tables(0).Rows(0).Item("pRowID"), "Deletion", "CommentLog")

                            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "Comment\" & Trim(Dataset.Tables(0).Rows(intCounter).Item("Attachment"))
                            IO.File.Delete(strFilePath)
                        Next
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete from Comment where ContextID = '" & arrChk(0) & "' and ContextType = '" & cboAssoType.SelectedItem.Value & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "Comment")
                    End If

                    'Enclosures
                    strQry = "Select pRowID, ImageName, ISNULL(ImagePathID,'') As ImagePathID from Enclosures Where ContextID='" & arrChk(0) & "' and ContextType = '" & cboAssoType.SelectedItem.Value & "'"
                    Dataset = CommonFxn.GetData(strQry)

                    If Dataset.Tables(0).Rows.Count > 0 Then
                        For intCounter = 0 To Dataset.Tables(0).Rows.Count - 1
                            'strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "Enclousers\" & Trim(Dataset.Tables(0).Rows(intCounter).Item("ImageName"))
                            strFilePath = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(Dataset.Tables(0).Rows(intCounter).Item("ImagePathID"))) & "Enclousers\" & Trim(Dataset.Tables(0).Rows(intCounter).Item("ImageName"))
                            IO.File.Delete(strFilePath)
                        Next
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete from Enclosures where ContextID = '" & arrChk(0) & "' and ContextType = '" & cboAssoType.SelectedItem.Value & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "Enclosures")
                    End If

                    'UDPs
                    If intJobDone >= 0 Then
                        strQry = "Delete from UDPs where ContextID = '" & arrChk(0) & "' and ContextType = '" & cboAssoType.SelectedItem.Value & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "UDPs")
                    End If
                    'Delay Penaties
                    If intJobDone >= 0 Then
                        strQry = "Delete from AssoDelayPenalties where AssoID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "AssoDelayPenalties")
                    End If
                    '-------------------------------------
                    'AssoHeader
                    If intJobDone >= 0 Then
                        strQry = "Delete from AssoHeader where pRowID = '" & arrChk(0) & "'and AssociateTypeID = '" & cboAssoType.SelectedItem.Value & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "AssoHeader")
                    End If


                ElseIf iAction = 1 Or iAction = 2 Then
                    If intJobDone >= 0 Then
                        strQry = "Update AssoHeader set recEnable = " & (iAction - 1) & " " & _
                            " where pRowID = '" & arrChk(0) & "' "
                        intJobDone = CommonFxn.ExecuteQuery(strQry, strAssoType & "|" & arrChk(0), IIf((iAction - 1) = 0, "Disabled", "Enabled"), "Associate Master")
                    End If
                    If intJobDone >= 0 Then
                        strQry = "Update AssoAddress set recEnable = " & (iAction - 1) & " " & _
                            " where AssoID = '" & arrChk(0) & "' "
                        intJobDone = CommonFxn.ExecuteQuery(strQry, strAssoType & "|" & arrChk(0), IIf((iAction - 1) = 0, "Disabled", "Enabled"), "Associate Address")
                    End If
                    If intJobDone >= 0 Then
                        strQry = "Update AssoContact set recEnable = " & (iAction - 1) & " " & _
                            " where AssoID = '" & arrChk(0) & "' "
                        intJobDone = CommonFxn.ExecuteQuery(strQry, strAssoType & "|" & arrChk(0), IIf((iAction - 1) = 0, "Disabled", "Enabled"), "Associate Contact")
                    End If
                    'If intJobDone >= 0 Then     ' And intRecEnable = 0 Then
                    '    strQry = "Update UserMaster set Status=" & intRecEnable & " " & _
                    '        " where fCommunityID = '" & arrChk(0) & "' "
                    '    intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), IIf(intRecEnable = 0, "Disabled", "Enabled"), "Associate Enclosures")
                    'End If


                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intJobDone >= 0, 1, 0) & "`" & arrChk(1)
            Next
            dtDtl = FillData()
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.AssoRight,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('ASSORIGHT', AssoRight, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Add Values -----------------------------------------------------
            sbScript.Append("function Detail(jAssoID, jMode) { " & vbNewLine)
            sbScript.Append("   OpenFormParamEx('" & IIf(intAssoMode = 2, strFormName, "AssoEntry.aspx") & "','GenTypeID=" & Trim(strGenTypeID) & "&OptionId=" & strOptionID & "&AssociateTypeID=" & cboAssoType.SelectedItem.Value & "&AssoType=" & strAssoType & "&AssoID=' + jAssoID + '&Mode=' + jMode +'&Param=" & intAssoMode & "|'+ GetValueByID('" & TxtSearch.ClientID & "'), '_blank','','');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Name.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Merge Suppliers ------------------------------------------------
            sbScript.Append("function jsMergeAssociateData(sAssoID, sAssoDs) { " & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', sAssoID);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionType', '', sAssoDs);" & vbNewLine)
            sbScript.Append("   jsOpenHelp(" & Chr(34) & "209" & Chr(34) & "," & Chr(34) & "hdMergeAssociateDescr" & Chr(34) & "," & Chr(34) & "hdMergeAssociateID" & Chr(34) & "," & Chr(34) & "btnMergeAssociate" & Chr(34) & "," & Chr(34) & "pRowID<>'" & Chr(34) & "+sAssoID+" & Chr(34) & "'" & Chr(34) & ");" & vbNewLine)
            '' sbScript.Append("   OpenFormParamEx('" & IIf(intAssoMode = 2, strFormName, "MergeAssociate.aspx") & "','GenTypeID=" & Trim(strGenTypeID) & "&OptionId=" & strOptionID & "&AssociateTypeID=" & cboAssoType.SelectedItem.Value & "&AssoType=" & strAssoType & "&AssoID=' + jAssoID + '&Mode=' + jMode +'&Param=" & intAssoMode & "|'+ GetValueByID('" & TxtSearch.ClientID & "'), '_blank','','');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function jsMergeAssociateDataNow() { " & vbNewLine)
            sbScript.Append("   var sAssoID1 = '', sAssoDs1 = '', sAssoID2 = '', sAssoDs2 = '', sRtnVal; " & vbNewLine)

            sbScript.Append("   sAssoDs1 = GetValueByID('hdBulkActionType','')  " & vbNewLine)
            sbScript.Append("   sAssoID1 = GetValueByID('hdBulkActionParameter','')  " & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType','','')  " & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter','','')  " & vbNewLine)

            sbScript.Append("   sAssoDs2 = GetValueByID('hdMergeAssociateDescr','')  " & vbNewLine)
            sbScript.Append("   sAssoID2 = GetValueByID('hdMergeAssociateID','')  " & vbNewLine)
            sbScript.Append("   SetValueByID('hdMergeAssociateDescr','','')  " & vbNewLine)
            sbScript.Append("   SetValueByID('hdMergeAssociateID','','')  " & vbNewLine)

            sbScript.Append("   if(IsBlank(sAssoID1) || IsBlank(sAssoID2)) return; " & vbNewLine)

            sbScript.Append("   if(!confirm('This shall move all data of ' + sAssoDs1 + ' to ' + sAssoDs2 +'!\n\nPlease Re-Confirm?')) return; " & vbNewLine)

            sbScript.Append("   sRtnVal = AssoRight.MergeAssociateData(sAssoID1, sAssoID2).value;" & vbNewLine)
            sbScript.Append("   if(sRtnVal != null && !IsBlank(sRtnVal)) alert(sRtnVal);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
