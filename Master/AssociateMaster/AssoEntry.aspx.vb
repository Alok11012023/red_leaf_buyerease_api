Namespace BuyerEaseBH

    Partial Class AssoEntry
        Inherits System.Web.UI.Page

#Region " Class level variables "
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dsAssoInfo, dsCommisionInfo, dsDepartmentOverHead As DataSet
        Public dtHdr, dtAdd, dtCont, dtProduct, dtDept, dtVendor, dtGroup, dtPenalties, _
            dtCustCompliance, dtAssoDept, dtSubTeam, dtDivision, dtAlliances, dtNominatedAlliances, _
            dtAssoLink, dtAssoMachineInfo, dtFormConfig As DataTable
        Public dr() As DataRow

        Public strGenTypeID, strOptionID, strAssoType, strAssociateTypeID, strpRowID, strSelectionCriteria, strColorID, strValue As String
        Public strRemoveStatus, strProfile, strAuditLog, strpGenRowID, strAllianceRoleString As String
        Public intDtFormat, intMode, intSaveSuccess, intErrorCode, i As Int16
        Public intTotalLicensesUsed, intTotalLicensesBought, IsTabView As Integer
        Public blnRefresh, blnStrChangeColorCode, flag As Boolean
        '------------------------------------------------------------
        Public dtTeamInfo, dtCommInfo As DataTable
        Public strTeamDef, strDisplayTeam, strCommDef, strDisplayComm, strFinYearID, strImageFileName As String
        Public bVal, blnCommissionView, blnCommissionEdit, blnNominatedAlliancesApplicable, blnAddressApplicable, blnContactApplicable, blnCommissionSetting As Boolean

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

#End Region

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(AssoEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '-----------------------------------------

            strGenTypeID = Trim(Request("GenTypeID"))
            strOptionID = Trim(Request("OptionID"))
            strAssoType = Trim(Request("AssoType"))
            strpRowID = Trim(Request("AssoID"))
            intMode = Val(Request("Mode"))
            strAssociateTypeID = Trim(Request("AssociateTypeID"))
            strAssoType = strAssociateTypeID
            strSelectionCriteria = Trim(Request("setDefValue"))

            strFinYearID = Trim(Request("FiscalYearID"))
            If Trim(strFinYearID) = "" Then strFinYearID = CommonFxn.FiscalYear.Item("FiscalYearID")

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            '-----------------------------------------            
            If Not Page.IsPostBack Then
                FrontObject.FillFiscalYear(cboFiscalYear)
                FrontObject.FindDropDown(cboFiscalYear, strFinYearID)
            End If
            If cboFiscalYear.Items.Count > 0 Then strFinYearID = cboFiscalYear.SelectedValue
            '-----------------------------------------
            If Trim(Request("hdAssoID")) <> "" Then strpRowID = Trim(Request("hdAssoID"))
            If CommonFxn.User.ContactType > 0 Then
                strpRowID = CommonFxn.User.ContactID
                strAssociateTypeID = IIf(CommonFxn.User.ContactType = 2, "02", "01")
            End If

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return SaveData()")
            Me.Title = strProfile & " Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildMiscMenus()
            dtFormConfig = FrontObject.GetFormConfig("ASSOENTRY" & Trim(strAssociateTypeID))
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("ASSOENTRY ")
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
#End Region
#Region " Tab View Config "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Sub SaveTabConfig(ByVal strFormID As String, ByVal intNewSetting As Int16)
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveTabConfig(strFormID, intNewSetting)
        End Sub
#End Region
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim drow As DataRow
            Dim intLoop As Integer

            strQry = " Select sys.SubDescr, sys.Form as Form " & _
                " from Sysdata22 sys " & _
                " Inner join UserRight us on us.optionID='" & strOptionID & "' " & _
                "       And Us.UserID='" & CommonFxn.User.ID & "' and us.Extraparam=sys.SubID " & _
                " Where sys.GenID = '31' And sys.MainID = '" & strGenTypeID & "' " & _
                "            And sys.SubID = '" & strAssociateTypeID & "' "
            dsAssoInfo = CommonFxn.GetData(strQry)
            If dsAssoInfo.Tables(0).Rows.Count < 1 Then Return False
            strProfile = dsAssoInfo.Tables(0).Rows(0).Item("SubDescr")
            ' ----------------------------------------------

            ' -- Load Associate Header  -----------------
            strQry = " Select Asso.pRowID As pRowID, Asso.AssoType, ISNULL(Asso.Name,'') Name, " & _
                " ISNULL(Asso.DisplayName,'') As DisplayName, ISNULL(Asso.Abbrv,'') As Abbrv, " & _
                " ISNULL(Asso.GroupID,'') as GroupID, ISNULL(Gp.SubDescr,'') as GroupName, " & _
                " ISNULL(Asso.CategoryID,'') as CategoryID, ISNULL(VendorProCapcity, 0) As VendorProCapcity, " & _
                " ISNULL(Address.pRowID,'') As AddressRowID, " & _
                " ISNULL(Address.Address,'') As Address, ISNULL(Address.City,'') As City, " & _
                " ISNULL(Address.Zip,'') As Zip, ISNULL(Address.State,'') As State, " & _
                " ISNULL(Address.CountryID,'') As CountryID, ISNULL(gdCountry.MainDescr,'') as CountryName, " & _
                " ISNULL(Address.ZoneID,'') As ZoneID, " & _
                " ISNULL(Address.CountryCode,'') as CountryCode, ISNULL(Address.CityCode,'') as CityCode, " & _
                " ISNULL(Address.PhoneNo1,'') As PhoneNo1, ISNULL(Address.PhoneNo2,'') As PhoneNo2, " & _
                " ISNULL(Address.PhoneNo3,'') As PhoneNo3, ISNULL(Address.Fax,'') As Fax, " & _
                " ISNULL(Address.Email,'') As Email, ISNULL(Address.WebURL,'') As WebURL, " & _
                "  " & _
                " ISNULL(Asso.CurrencyID,'') As CurrencyID, ISNULL(Asso.ShipViaID,'') As ShipViaID, " & _
                " ISNULL(Asso.PriceTermID,'') As PriceTermID, ISNULL(Asso.PayTermID,'') As PayTermID, " & _
                " ISNULL(Asso.ShipmenttermID,'') As ShipmenttermID, " & _
                " Asso.ShipmentActual, Asso.ContainerInfo, ISNULL(Asso.ShortageAllowed, 0) As ShortageAllowed, " & _
                " ISNULL(Asso.ExcessAllowed, 0) As ExcessAllowed, ISNULL(Asso.PenaltyPage, 0) As PenaltyPage, " & _
                " ISNULL(Asso.EstYear,'') as EstYear, ISNULL(Asso.TurnoverYear,'') as TurnoverYear, " & _
                " ISNULL(Asso.RsTurnover,'') as RsTurnOver, ISNULL(Asso.DollarTurnover,'') as DollarTurnover, " & _
                " " & _
                " Asso.CIN, Asso.RBI, Asso.IEC, Asso.PAN, Asso.TAN, Asso.CST, Asso.TIN, Asso.Roles, ISNULL(Asso.ST,'') As ST, " & _
                " ISNULL(Asso.WorkFlowID,'') As WorkFlowID, ISNULL(TnI.ProdRoute,'') As WorkFlowDs, " & _
                " ISNULL(Asso.SRWorkFlowID,'') As SRWorkFlowID, ISNULL(SRTnI.ProdRoute,'') As SRWorkFlowDs, " & _
                " " & _
                " ISNULL((Select NewColorID From AssoColor where pRowID=ISNULL((Select Max(CI.pRowID) from AssoColor CI where AssoID='" & strpRowID & "' ),'')),0)As ColorID,  " & _
                " (Select count(*) from AssoColor where AssoID='" & strpRowID & "' And AssoType='" & strAssociateTypeID & "' ) as Count, " & _
                " " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = Asso.AssociateTypeID And e1.ContextID = Asso.pRowID And e1.IsMandatory = 1) As MandatoryEnclCount, " & _
                " (Select Count(*) from Enclosures e2 Where e2.ContextType = Asso.AssociateTypeID And e2.ContextID = Asso.pRowID And e2.IsMandatory = 0) As EnclCount, " & _
                " " & _
                " BusinessProjection = (Case When AssoProj.pRowID is not null Then AssoProj.BusinessProjection " & _
                "           Else ISNULL((Select SUM(DeptProj.BusinessProjection) From AssoBusinessProjection DeptProj " & _
                "                           Where DeptProj.AssoMainID = Asso.AssociateTypeID " & _
                "                               And DeptProj.AssoID = Asso.pRowID And DeptProj.DeptID is not null " & _
                "                               And DeptProj.FinYrID = '" & strFinYearID & "'),0)  " & _
                "           End ), 0 As BussProjDirty, " & _
                " " & _
                " chkApprove = (Case When ApproveDt is null Then 0 Else 1 End), ApproveDt, Asso.recEnable, " & _
                " ISNULL(Asso.IntroBy,'') As IntroBy, Asso.IntroducedOnDt As IntroOn, " & _
                " Asso.ICFormat, Asso.ICNumber, ISNULL(Asso.ICSign1,'') As ICSign1, ISNULL(Asso.ICSign2,'') As ICSign2, " & _
                " ISNULL(Asso.ICDateCaption,'') As ICDateCaption, ISNULL(Asso.ICInspDateCaption,'') As ICInspDateCaption, " & _
                " ISNULL(Asso.Remarks,'') As Remarks, ISNULL(co.pRowID,'') As CoRowID, ISNULL(um.UserName,'') As recUserName, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Asso.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Asso.recAddDt) recAddDt,Isnull(Asso.LogoImage,'') as LogoImage,Isnull(Asso.LogoExtn,'') as LogoExtn, " & _
                " ISNULL(Asso.VirtualDeptID,'') AS VirtualDeptID, ISNULL(Asso.DCPage,0) As DCPage, ISNULL(Asso.PMPage,0) As PMPage,Asso.GSTApplicable " & _
                " " & _
                " From AssoHeader Asso " & _
                " Left join AssoAddress Address on Address.AssoID = Asso.pRowID and Address.AddrType='01' " & _
                " Left join CompanyMaster co on co.AssoID = Asso.pRowID " & _
                " Left outer join gdCountry gdCountry on Address.CountryID = gdCountry.pGenRowID " & _
                " Left outer join TnAMasterRoute TnI on TnI.pRowID  = Asso.WorkFlowID " & _
                " Left outer join TnAMasterRoute SRTnI on SRTnI.pRowID  = Asso.SRWorkFlowID " & _
                " Left outer join UserMaster um On um.pUserID = Asso.recUser " & _
                " Left join AssoBusinessProjection AssoProj on AssoProj.AssoMainID = Asso.AssociateTypeID " & _
                "               And AssoProj.AssoID = Asso.pRowID And AssoProj.DeptID is null " & _
                "               And AssoProj.FinYrID = '" & strFinYearID & "' " & _
                " Left join GenMst Gp on Asso.GroupID = Gp.pGenRowID  and Gp.GenID = '040' " & _
                " Where Asso.pRowID='" & strpRowID & "' And Asso.AssociateTypeID = '" & strAssociateTypeID & "' "
            ' ----------------------------------------------
            dsAssoInfo = CommonFxn.GetData(strQry)
            dtHdr = dsAssoInfo.Tables(0)

            If dtHdr.Rows.Count < 1 Then
                If CommonFxn.User.ContactType > 0 Then Return False
                intMode = 1
                strpRowID = ""
                drow = dtHdr.NewRow()
                drow.Item("pRowID") = strpRowID
                drow.Item("AssoType") = strAssociateTypeID
                drow.Item("Name") = ""
                drow.Item("DisplayName") = ""
                drow.Item("Abbrv") = ""
                drow.Item("Address") = ""
                drow.Item("City") = ""
                drow.Item("Zip") = ""
                drow.Item("State") = ""
                drow.Item("CountryID") = ""
                drow.Item("CountryName") = ""
                drow.Item("PhoneNo1") = ""
                drow.Item("PhoneNo2") = ""
                drow.Item("PhoneNo3") = ""
                drow.Item("Fax") = ""
                drow.Item("Roles") = ""
                drow.Item("Email") = ""
                drow.Item("WebURL") = ""
                drow.Item("IntroBy") = ""
                drow.Item("recEnable") = 1
                drow.Item("chkApprove") = 0
                drow.Item("ApproveDt") = DBNull.Value
                drow.Item("CurrencyID") = ""
                drow.Item("ShipViaID") = ""
                drow.Item("ShipmenttermID") = ""
                drow.Item("PriceTermID") = ""
                drow.Item("PayTermID") = ""
                drow.Item("EstYear") = ""
                drow.Item("TurnoverYear") = ""
                drow.Item("DollarTurnover") = ""
                drow.Item("RsTurnover") = ""
                drow.Item("CountryCode") = ""
                drow.Item("CityCode") = ""
                drow.Item("GroupID") = ""
                drow.Item("GroupName") = ""
                drow.Item("CategoryID") = ""
                drow.Item("AddressRowID") = ""
                drow.Item("ZoneID") = ""
                drow.Item("Remarks") = ""
                drow.Item("ColorID") = 0
                drow.Item("Count") = 0
                drow.Item("ShortageAllowed") = 0
                drow.Item("ExcessAllowed") = 0
                drow.Item("PenaltyPage") = 0
                drow.Item("BussProjDirty") = 0
                drow.Item("BusinessProjection") = 0
                drow.Item("ShipmentActual") = 0
                drow.Item("ContainerInfo") = 1
                drow.Item("ICFormat") = 0
                drow.Item("ICNumber") = 0
                drow.Item("VendorProCapcity") = 0 '' Added By Niraj 25-Aprl-2015
                drow.Item("ICSign1") = ""
                drow.Item("ICSign2") = ""

                drow.Item("ICDateCaption") = ""
                drow.Item("ICInspDateCaption") = ""

                drow.Item("CIN") = ""
                drow.Item("RBI") = ""
                drow.Item("IEC") = ""
                drow.Item("PAN") = ""
                drow.Item("TAN") = ""
                drow.Item("CST") = ""
                drow.Item("TIN") = ""
                drow.Item("ST") = ""

                drow.Item("WorkFlowID") = "" : drow.Item("WorkFlowDs") = ""
                drow.Item("SRWorkFlowID") = "" : drow.Item("SRWorkFlowDs") = ""
                drow.Item("CoRowID") = ""
                drow.Item("LogoImage") = ""
                drow.Item("LogoExtn") = ""
                drow.Item("VirtualDeptID") = ""
                drow.Item("DCPage") = 0
                drow.Item("PMPage") = 0
                drow.Item("GSTApplicable") = 1
                dtHdr.Rows.Add(drow)
            Else
                intMode = 0
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If

            Dim strFileName, strFilePath As String
            strFileName = Trim(dtHdr.Rows(0).Item("LogoImage"))
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
             & "Images\AssoImage\" & strFileName
            If Trim(strFileName) <> "" And UCase(Dir(strFilePath)) = UCase(strFileName) Then
                strImageFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                 & "Images/AssoImage/" & strFileName
            End If
            '--Team Function----------------------
            TeamInfo()
            '-------------------------------------

            '----------Commision Funtion-----------
            CommisionInfo()
            '--------------------------------------

            '=== Other Datatables=====================================
            ' -- Load Associate Addresses -----------------
            strQry = " Select Asd.pRowID, Asd.AddrType, ISNULL(ud.SubDescr,ISNULL(sys.SubDescr,'')) As Type, " & _
                " Asd.Name, Asd.DisplayName, Asd.Email, Asd.WebURL, " & _
                " Asd.Address, Asd.City, Asd.Zip, Asd.State, ISNULL(Asd.CountryID,'') As CountryID, " & _
                " Asd.PhoneNo1, Asd.PhoneNo2, Asd.PhoneNo3, Asd.Fax, isnull(asd.CountryCode,'') as CountryCode, " & _
                " ISNULL(Asd.CityCode,'') as CityCode, ISNULL(Asd.chrVal1,'') As chrVal1, ISNULL(Asd.DefaultShipTo,0) As DefaultShipTo, " & _
                " ISNULL(gdCountry.MainDescr,'') as CountryName, 0 As recDirty, 0 as RemoveFlag " & _
                " From AssoAddress asd " & _
                " Left Join sysData22 sys on sys.GenID ='33' and sys.MainID = Asd.AssoMainID And sys.SubID = Asd.AddrType " & _
                " Left join UserData22 ud on ud.GenID = sys.GenID And ud.MainID = sys.MainID And ud.SubID = sys.SubID " & _
                " Left outer join gdCountry gdCountry On Asd.CountryID = gdCountry.pGenRowID " & _
                " Where Asd.AssoID = '" & strpRowID & "' And asd.AddrType <> '01' " & _
                " Order By asd.AddrType, asd.pRowID "
            ' ----------------------------------------------

            ' -- Load Associate Contact --------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select Asd.pRowID, Asd.ContType, ISNULL(ud.SubDescr,ISNULL(sys.SubDescr,'')) As Type, " & _
                " Asd.Name, Asd.DisplayName, Asd.Designation, "
            If strAssociateTypeID = "01" Then
                strQry &= "ISNULL(GM.MainDescr,'') as Department, "
            Else
                strQry &= " ISNULL(asd.Department,'') as Department, "
            End If

            strQry &= " ISNULL(asd.DeptID,'') as DeptID, asd.StationAt, asd.DirectNo, asd.Extension, Asd.Email, Asd.WebURL, " & _
                " Asd.ResiAddress, Asd.City, Asd.Zip, Asd.State, ISNULL(Asd.CountryID,'') As CountryID, " & _
                " Asd.PhoneNo1, Asd.PhoneNo2, Asd.PhoneNo3, Asd.Fax,ISNULL(Asd.CountryCode,'') As CountryCode," & _
                " ISNULL(Asd.CityCode,'') as Citycode, Asd.LeaseTill, " & _
                " ISNULL(gdCountry.MainDescr,'') as CountryName, asd.recEnable, 0 As recDirty, 0 as RemoveFlag, " & _
                " ISNULL((Select Count(*) From UserMaster um Where um.fCommunityID = asd.AssoID " & _
                " And um.fContactID = asd.pRowID And um.recEnable = 1 " & _
                " And IsNull(LeaseTill,DateAdd(d,10,getdate())) >= DateAdd(d,-1,getdate())),0) As ActualUsers ," & _
                " " & _
                " ISNULL(ld.pUserID,'') As LoginID, ld.LeaseTill As LoginLeaseTill, " & _
                " ISNULL(DateDiff(d,ld.LeaseTill,getdate()),0) As IsLeaseExpired, ISNULL(ld.recEnable,0) As LoginEnable, " & _
                " ISNULL(ld.LoginName,'') As LoginName, ISNULL(ld.UserName,'') As LoginUserName, " & _
                " " & _
                " ISNULL(AssoAddress.DisplayName,'') as OfficeName,Isnull(AssoAddress.Address,'') as OfficeAddress," & _
                " ISNULL(AssoAddress.City,'') as OfficeCity,ISNULL(AssoAddress.State,'') as OfficeState, " & _
                " ISNULL(AssoAddress.Zip,'') as OfficeZIP,ISNULL(gdco.MainDescr,'') as OfficeCountry " & _
                " From AssoContact asd " & _
                " Left join AssoAddress AssoAddress on AssoAddress.pRowID=asd.StationatID " & _
                " Left join gdCountry gdco on gdco.pGenRowid= AssoAddress.CountryID " & _
                " Left Join sysData22 sys on sys.GenID ='34' and sys.MainID = Asd.AssoMainID And sys.SubID = Asd.ContType " & _
                " Left join UserData22 ud on ud.GenID = sys.GenID And ud.MainID = sys.MainID And ud.SubID = sys.SubID " & _
                " Left outer join gdCountry gdCountry On Asd.CountryID = gdCountry.pGenRowID " & _
                " Left outer join UserMaster ld On ld.fContactID = asd.AssoID And ld.fCommunityID = asd.pRowID " & _
                " Left Join AssoDepartment AD on AD.pRowID = asd.DeptID " & _
                " Left Join GenMst GM On GM.pGenRowID = AD.DeptID  And GM.GenID = '315' " & _
                " Where Asd.AssoID = '" & strpRowID & "' "
            If Trim(CommonFxn.User.ContactID) <> "" Then strQry &= " And asd.pRowID='" & CommonFxn.User.ContactID & "' "
            strQry &= " Order By asd.ContType, asd.DisplayName, asd.pRowID "
            ' ----------------------------------------------

            '--Load Product---------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select ISNULL(pRowId,'') as pRowID, 1 as IsSelected, " & _
                " ISNULL(AP.ProductID,'') as ProductID, ISNULL(GM.MainDescr,'') as ProductDescr, " & _
                " ISNULL(GM.chrVal3,'') as SubCategoryID, ISNULL(GMSC.MainDescr,'') as SubCategoryDescr, " & _
                " ISNULL(GMSC.chrVal1,'') as CategoryID, ISNULL(GMC.MainDescr,'') as CategoryDescr " & _
                " from AssoProduct AP " & _
                " Left Join GenMst GM On GM.pGenRowID = AP.ProductID And GM.GenID = '035' " & _
                " Left Join GenMst GMSC On GMSC.pGenRowID = GM.chrVal3 And GMSC.GenID = '020' " & _
                " Left Join GenMst GMC On GMC.pGenRowID = GMSC.chrVal1 And GMC.GenID = '015' " & _
                " Where AssoID = '" & strpRowID & "' And AssoMainID = '" & strAssociateTypeID & "'" & _
                " Order By CategoryDescr, SubCategoryDescr, ProductDescr"
            '----------------------------------------------------

            '-- Load Expo Links ---------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select ISNULL(asl.pRowID,'') As pRowID, sys.MainID As AssoType, " & _
                " sys.SubID as LinkTypeID, sys.SubDescr as LinkTypeDescr ," & _
                " ISNULL(asl.WebURL,'') As Link, 0 As recDirty, 0 as RemoveFlag " & _
                " From SySData22 sys " & _
                " Left Join AssoLink asl  on sys.MainID = asl.AssoType And sys.SubID = asl.LinkType And asl.AssoID = '" & strpRowID & "' " & _
                " Where sys.GenID ='100' And Convert(int,sys.MainID) = '" & Val(strAssociateTypeID) & "' " & _
                " Order By LinkTypeID, asl.pRowID "
            ' ---------------------------------------------------------

            '--Load Department-----------------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select '000' As pRowID, 0 as RemoveFlag, 1 As IsSelected, " & _
                " '000' as DeptID, 'Department Not Specified' as DeptDescr, 0 as BusinessProjection, 0 as BussProjDirty, " & _
                " 0 As DeptTeamMode, CONVERT(VARCHAR(10),'') As DeptTeamID, CONVERT(VARCHAR(MAX),'') As DeptTeamName, 0 As DeptTeamDirty, " & _
                " 0 As DeptCommissionsMode, Convert(money,0) As DeptCommissionsPage, 0 As DeptCommissionsLeadTime, CONVERT(VARCHAR(MAX),'') As DeptCommissionDs, " & _
                " 0 As DeptCommissionsDirty, 0 As Freights, '' As OverHeads, " & _
                " Isnull((Select Dbo.AssoDepartmentOverHead('000','2',ah.pRowID)),'') As Taxes, " & _
                " ISNULL((Select dbo.GetAssoDeptCommissionSetting('000',ah.pRowID)),'') As CommissionSetting " & _
                " From AssoHeader ah " & _
                " Where ah.pRowID = '" & strpRowID & "' And ah.AssociateTypeID = '" & strAssociateTypeID & "'  And ISNULL(ah.VirtualDeptID,'') = '000'" & _
                " " & _
                " UNION All " & _
                " " & _
                " Select ISNULL(ASD.pRowId,'') as pRowID, 0 as RemoveFlag, 1 As IsSelected, " & _
                " ISNULL(ASD.DeptID,'') as DeptID, ISNULL(GM.MainDescr,'') as DeptDescr, " & _
                " ISNULL(DeptProj.BusinessProjection,0) as BusinessProjection, 0 as BussProjDirty, " & _
                " 0 As DeptTeamMode, CONVERT(VARCHAR(10),'') As DeptTeamID, CONVERT(VARCHAR(MAX),'') As DeptTeamName, 0 As DeptTeamDirty, " & _
                " 0 As DeptCommissionsMode, Convert(money,0) As DeptCommissionsPage, 0 As DeptCommissionsLeadTime, CONVERT(VARCHAR(MAX),'') As DeptCommissionDs, " & _
                " 0 As DeptCommissionsDirty,Isnull(Freights,0) As Freights,Isnull((Select Dbo.AssoDepartmentOverHead(ASD.pRowId,'8,9',ASD.AssoID)),'') As OverHeads, " & _
                " Isnull((Select Dbo.AssoDepartmentOverHead(ASD.pRowId,'2',ASD.AssoID)),'') As Taxes, " & _
                " ISNULL((Select dbo.GetAssoDeptCommissionSetting(ASD.pRowID,ASD.AssoID)),'') As CommissionSetting" & _
                " From AssoDepartment ASD " & _
                " Left Join GenMst GM On GM.pGenRowID = ASD.DeptID And GenID = '315' " & _
                " Left join AssoBusinessProjection DeptProj on DeptProj.AssoMainID = ASD.AssoMainID " & _
                "               And DeptProj.AssoID = ASD.AssoID And DeptProj.DeptID = ASD.pRowID " & _
                "               And DeptProj.FinYrID = '" & strFinYearID & "' " & _
                " Where ASD.AssoID = '" & strpRowID & "' And ASD.AssoMainID = '" & strAssociateTypeID & "' " & _
                " Order By pRowID "
            '----------------------------------------------------------

            '--Load Vendor Other Details-------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select ISNULL(pRowId,'') as pRowID, ISNULL(ClientName,'') as ClientName, " & _
                " ISNULL(USTurnover,'') as USTurnover, ISNULL(TurnoverYear,0) as TurnoverYear, " & _
                " 1 As IsSelected" & _
                " from AssoVendorDetails " & _
                " Where AssoID = '" & strpRowID & " ' And AssoMainID = '" & strAssociateTypeID & "' "
            '----------------------------------------------------------

            ' -- Load Penalties ---------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select pRowID, PenaltySymbol, PenaltySlab, PenaltyPage, 1 As IsSelected" & _
                " From AssoDelayPenalties " & _
                " Where AssoID = '" & strpRowID & "' " & _
                " Order by PenaltySymbol, PenaltySlab "
            ' ----------------------------------------------------------

            ' --- Load Compliance --------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select CustComp.pRowID, " & _
                " ISNULL(CustComp.ComplianceRowID,'') AS ComplianceRowID, ISNULL(Comp.Descr,'') As CompDescr , " & _
                " ISNULL(CustComp.ComplianceRateID,'') AS ComplianceRateID,  " & _
                " SignDescr = ISNULL(CriteriaDescr,'') +' ('+ ISNULL(SignDescr,'') + lTrim(rTrim(ISNULL(Marks,0))) +')', " & _
                " 0 as recDirty, 1 As IsSelected " & _
                " From AssoCustomerCompliance CustComp " & _
                " Inner Join ComplianceHeader Comp on Comp.pRowID = CustComp.ComplianceRowID  " & _
                " Left Join ComplianceCriteria CompCrt on CompCrt.pRowID = CustComp.ComplianceRateID " & _
                " Where CustComp.AssoID = '" & strpRowID & "' and CustComp.AssoMainID = '" & strAssociateTypeID & "'" & _
                " Order by CustComp.pRowID "
            '-----------------------------------------------------------

            '-- Load Teams for Departments -----------------------------
            strQry &= "            " & Chr(253) & "            " & _
               " Select '' As SubTeamID, '[not selected]' As SubTeamName, 0 as recType UNION " & _
               " Select st.pRowID As SubTeamID, st.UserName As SubTeamName, 1 as recType " & _
               " From SubTeamHeader st " & _
               " Where st.recEnable=1 " & _
               "       And st.UserType = '" & IIf(strAssociateTypeID = "02", "03", "01") & "' " & _
               " Order by recType, SubTeamName "
            '-----------------------------------------------------------

            '-- Load Divisions -----------------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select th.pRowID As TeamID, th.TeamDescr, CoUM.UserName As CoUserName, 0 As IsDirty, " & _
                " ISNULL((Select Count(*) From AssoDivision td " & _
                " 	Where td.TeamID = th.pRowID And td.AssoID = '" & strpRowID & "'),0) as IsSelected " & _
                " From TeamHdr th " & _
                " Inner Join UserMaster CoUM on CoUM.pUserID = th.CoUserID " & _
                " Order by IsSelected Desc, th.TeamDescr "
            '-----------------------------------------------------------

            '-- Load Alliances -----------------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select sys.MainID As AllianceTypeID, ISNULL(ur.MainDescr,sys.MainDescr) As AllianceTypeDs " & _
                " From SysData22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                " Where sys.GenID='38' And ISNULL(ur.numVal1,sys.numVal1)=1 " & _
                " Order by sys.AddOnInfo, AllianceTypeID "
            '-----------------------------------------------------------

            '-- Load Nominated Alliances -------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select aa.AllianceID, al.DisplayName As AllianceName, al.Roles,1 As IsSelected" & _
                " From AssoAlliances aa " & _
                " Inner Join AssoHeader al on al.pRowID = aa.AllianceID " & _
                " Where aa.AssoID = '" & strpRowID & "' " & _
                " Order by AllianceName "
            '-----------------------------------------------------------

            '-- Load Asso Machine Info ----------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " SELECT pRowID, EffectDate, ActivityID, AllocateQty, TotalQty, 0 As recDirty" & _
                " FROM AssoMachineInfo" & _
                " WHERE AssoID = '" & strpRowID & "' And AssoType ='" & strAssociateTypeID & "' " & _
                " ORDER BY EffectDate "
            '-----------------------------------------------------------

            dsAssoInfo = CommonFxn.GetData(strQry)
            dtAdd = dsAssoInfo.Tables(0)
            dtCont = dsAssoInfo.Tables(1)
            dtProduct = dsAssoInfo.Tables(2)
            dtAssoLink = dsAssoInfo.Tables(3)
            dtDept = dsAssoInfo.Tables(4)
            dtVendor = dsAssoInfo.Tables(5)
            dtPenalties = dsAssoInfo.Tables(6)
            dtCustCompliance = dsAssoInfo.Tables(7)
            dtSubTeam = dsAssoInfo.Tables(8)
            dtDivision = dsAssoInfo.Tables(9)
            dtAlliances = dsAssoInfo.Tables(10)
            dtNominatedAlliances = dsAssoInfo.Tables(11)
            dtAssoMachineInfo = dsAssoInfo.Tables(12)
            '-----------------------------------------------

            ' -- Get User License Information --------------------------------------
            intTotalLicensesBought = CommonFxn.User.LoadLicenseAllocated(Val(strAssociateTypeID))
            intTotalLicensesUsed = CommonFxn.User.LoadLicenseConsumed(Val(strAssociateTypeID))
            ' ----------------------------------------------------------------------

            ' -- Build Alliance Role String ---------------------------------
            strAllianceRoleString = ""
            For intLoop = 0 To dtAlliances.Rows.Count - 1
                strAllianceRoleString &= IIf(Trim(strAllianceRoleString) = "", "", "|") _
                    & Trim(dtAlliances.Rows(intLoop).Item("AllianceTypeDs"))
            Next
            ' ---------------------------------------------------------------

            '--- Calling Set Mode Function -----------------
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001", strAssociateTypeID) Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strAssociateTypeID), 2, 0)
            End If
            blnCommissionEdit = CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "036", strAssociateTypeID)
            If blnCommissionEdit Then
                blnCommissionView = True
            Else
                blnCommissionView = CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "035", strAssociateTypeID)
            End If
            blnCommissionSetting = CommonFxn.GetValidationValue(108) > 0
            '-----------------------------------------------

            '==== Calling LoadCombos Function --------------
            LoadCombos()
            btnUpdate.Visible = intMode > 0

            cboCategory.Visible = intMode > 0 And cboCategory.Items.Count > 1
            cboShipmentActual.Visible = intMode > 0 And cboShipmentActual.Items.Count > 1

            cboICFormat.Enabled = intMode > 0 And cboICFormat.Items.Count > 1
            cboICNumber.Enabled = intMode > 0 And cboICNumber.Items.Count > 1
            CboColorCode.Visible = intMode > 0 And CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "012", strAssociateTypeID)
            btnRemImage.Visible = intMode > 0 And Trim(strpRowID) <> "" And Trim(strImageFileName) <> "" And Val(strAssociateTypeID) = 91  'Added By Vinay Rai For logo of Company
            cboCurrency.Visible = intMode > 0 And cboCurrency.Items.Count > 1
            cboPriceTerm.Visible = intMode > 0 And cboPriceTerm.Items.Count > 1
            cboPayTerm.Visible = intMode > 0 And cboPayTerm.Items.Count > 1
            cboShipVia.Visible = intMode > 0 And cboShipVia.Items.Count > 1
            cboShipmentTerm.Visible = intMode > 0 And cboPayTerm.Items.Count > 1
            cboContainerInfo.Visible = intMode > 0 And cboContainerInfo.Items.Count > 1

            ' -- Populate Team & Commission Values into Department ----------
            TeamIntoDept()
            '-----------------------------------------------
            Return True
        End Function

        Private Sub LoadCombos()
            If Page.IsPostBack Then Exit Sub
            Dim strValue As String

            '-- Fill Terms Combo ---------------------------
            If strAssociateTypeID = "01" Then
                FrontObject.FillGenDef(cboCurrency, "180", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", "", "[not selected]")
                FrontObject.FillGenDef(cboShipVia, "175", "", "", "[not selected]")
                FrontObject.FillGenDef(cboPriceTerm, "165", "", "", "[not selected]")
                FrontObject.FillGenDef(cboPayTerm, "170", "", "", "[not selected]")
                FrontObject.FillGenDef(cboShipmentTerm, "160", "", "", "[not selected]")
                FrontObject.FillGenDef(cboICSign1, "076", "", "", "[none]")
                FrontObject.FillGenDef(cboICSign2, "076", "", "", "[none]")

                FrontObject.FillDropDown(cboShipmentActual, "Vessel Sailed-out~0|Invoice Loaded (BL/AWB defined)~1|Invoice Ready~2|Invoice Made (Ex-factory Date)~3|Invoice Made (Goods Receiving Date)~4|Invoice Made (Documents Receiving Date)~5") '' |Final Inspection Date~8")
                FrontObject.FillDropDown(cboContainerInfo, "Optional~0|Mandatory~1")
                strValue = "Not Applicable~0"
                If CommonFxn.GetFeature("900081035") Then strValue &= "|Generic Format~1"
                If CommonFxn.GetFeature("900081036") Then strValue &= "|Special Format~2"
                If CommonFxn.GetFeature("900081037") Then strValue &= "|Special Format~3"
                FrontObject.FillDropDown(cboICFormat, strValue)
                FrontObject.FillDropDown(cboICNumber, "Running Sr. No~1|Seperate Series~2|Free Format~7")

                FrontObject.FindDropDown(cboCurrency, dtHdr.Rows(0).Item("CurrencyID"))
                FrontObject.FindDropDown(cboShipVia, dtHdr.Rows(0).Item("ShipViaID"))
                FrontObject.FindDropDown(cboPriceTerm, dtHdr.Rows(0).Item("PriceTermID"))
                FrontObject.FindDropDown(cboPayTerm, dtHdr.Rows(0).Item("PayTermID"))
                FrontObject.FindDropDown(cboShipmentTerm, dtHdr.Rows(0).Item("ShipmenttermID"))
                FrontObject.FindDropDown(cboShipmentActual, dtHdr.Rows(0).Item("ShipmentActual"))
                FrontObject.FindDropDown(cboContainerInfo, dtHdr.Rows(0).Item("ContainerInfo"))

                FrontObject.FindDropDown(cboICFormat, dtHdr.Rows(0).Item("ICFormat"))
                FrontObject.FindDropDown(cboICNumber, dtHdr.Rows(0).Item("ICNumber"))
                FrontObject.FindDropDown(cboICSign1, Trim(dtHdr.Rows(0).Item("ICSign1")))
                FrontObject.FindDropDown(cboICSign2, Trim(dtHdr.Rows(0).Item("ICSign2")))

                cboICFormat.Attributes.Add("onchange", "SetICValues()")
            End If

            FrontObject.FillDropDown(CboColorCode, "Red~0|Yellow~1|Green~2")
            FrontObject.FindDropDown(CboColorCode, dtHdr.Rows(0).Item("ColorID"))

            FrontObject.FillGenDef(cboCategory, "305", "SubDescr", "MainID = '" & strAssociateTypeID & "'", "[not selected]")
            FrontObject.FindDropDown(cboCategory, dtHdr.Rows(0).Item("CategoryID"))
        End Sub
        Private Sub BuildMiscMenus()
            Dim strSql As String

            '--- Fill Address Menu -------------------------
            strSql = "Select " & strAssociateTypeID & " As id, Convert(int, null) As Parent_ID, " & _
                " Convert(varchar(255), 'Add') As Title, Convert(varchar(255), '') As URL, Convert(varchar(255), '') As Image, 0 As Sequence " & _
                " Where 1=1 " & _
                "           UNION               " & _
                " Select Convert(int, sys.SubID)+100 As id, " & strAssociateTypeID & " As Parent_ID, " & _
                " ISNULL(ud.SubDescr,sys.SubDescr) As Title, " & _
                " 'javascript:AddrDtlEdit('''','+sys.SubID+')' As URL, " & _
                " Convert(varchar(255), '') As Image, Convert(int, sys.SubID) As Sequence " & _
                " From sysData22 sys " & _
                " Left join UserData22 ud on ud.GenID = sys.GenID And ud.MainID = sys.MainID And ud.SubID = sys.SubID " & _
                " Where sys.GenID ='33' And sys.MainID = '" & strAssociateTypeID & "' " & _
                "       And ISNULL(ud.numVal1,sys.numVal1) = 1 And sys.SubID <> '01' " & _
                " Order by ID "
            dsAssoInfo = CommonFxn.GetData(strSql)
            Try
                FrontObject.CreateC1Menu(mnuAddressType, dsAssoInfo.Tables(0).DefaultView())
                blnAddressApplicable = Trim(dtHdr.Rows(0).Item("AddressRowID")) <> "" _
                    And dsAssoInfo.Tables(0).Select("Parent_ID is not null").Length > 0
            Catch ex As Exception
            End Try
            '-----------------------------------------------

            '--- Fill Contact Menu -------------------------
            strSql = "Select " & strAssociateTypeID & " As id, Convert(int, null) As Parent_ID, " & _
                " Convert(varchar(255), 'Add') As Title, Convert(varchar(255), '') As URL, Convert(varchar(255), '') As Image, 0 As Sequence " & _
                " Where 1=1 " & _
                "           UNION               " & _
                " Select Convert(int, sys.SubID)+100 As id, " & strAssociateTypeID & " As Parent_ID, " & _
                " ISNULL(ud.SubDescr,sys.SubDescr) As Title, " & _
                " 'javascript:ContactDtlEdit('''','+sys.SubID+')' As URL, " & _
                " Convert(varchar(255), '') As Image, Convert(int, sys.SubID) As Sequence " & _
                " From sysData22 sys " & _
                " Left join UserData22 ud on ud.GenID = sys.GenID And ud.MainID = sys.MainID And ud.SubID = sys.SubID " & _
                " Where sys.GenID ='34' And sys.MainID = '" & strAssociateTypeID & "' " & _
                "       And ISNULL(ud.numVal1,sys.numVal1) = 1 " & _
                " Order by ID "
            dsAssoInfo = CommonFxn.GetData(strSql)
            Try
                FrontObject.CreateC1Menu(mnuContactType, dsAssoInfo.Tables(0).DefaultView())
                blnContactApplicable = dsAssoInfo.Tables(0).Select("Parent_ID is not null").Length > 0
            Catch ex As Exception
            End Try
            '-----------------------------------------------

            '--- Fill Nominated Alliances Menu -------------
            strSql = "Select " & strAssociateTypeID & " As id, Convert(int, null) As Parent_ID, " & _
                " Convert(varchar(255), 'Add') As Title, Convert(varchar(255), '') As URL, Convert(varchar(255), '') As Image, 0 As Sequence " & _
                " Where 1=1 " & _
                "           UNION               " & _
                " Select Convert(int, sys.MainID)+100 As id, " & strAssociateTypeID & " As Parent_ID, " & _
                " ISNULL(ud.MainDescr,sys.MainDescr) As Title, " & _
                " 'javascript:NominatedAlliances_AddNominatedAlliances('+sys.MainID+')' As URL, " & _
                " Convert(varchar(255), '') As Image, Convert(int, sys.MainID) As Sequence " & _
                " From sysData22 sys " & _
                " Left join UserData22 ud on ud.GenID = sys.GenID And ud.MainID = sys.MainID And ud.SubID = sys.SubID " & _
                " Where sys.GenID ='38' And ISNULL(ud.numVal1,sys.numVal1) = 1 " & _
                "       And ISNULL(ud.numVal2,sys.numVal2) in (" & IIf(strAssociateTypeID = "02", "2,3", IIf(strAssociateTypeID = "01", "1,3", "555")) & ") " & _
                " Order by ID "
            dsAssoInfo = CommonFxn.GetData(strSql)
            Try
                FrontObject.CreateC1Menu(mnuNominatedAlliances, dsAssoInfo.Tables(0).DefaultView())
                blnNominatedAlliancesApplicable = dsAssoInfo.Tables(0).Select("Parent_ID is not null").Length > 0
            Catch ex As Exception
            End Try
            '-----------------------------------------------

            '--- Fill Financial Year Menu ------------------
            mnuBusinessDone.Visible = False
            If InStr("__01__02__91__", strAssociateTypeID) > 0 Then
                strSql = " Select DISTINCT dbo.GetFiscalYear(ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)) " & _
                " From POHdr Where Convert(int, POHdr.Status) in (0, 20, 65) "
                If Val(strAssociateTypeID) = 1 Then ' Customer
                    strSql &= " And POHdr.CustomerID = '" & strpRowID & "' And Convert(int, POHdr.POType) < 50 "
                ElseIf Val(strAssociateTypeID) = 2 Then ' Vendor
                    strSql &= " And POHdr.VendorID = '" & strpRowID & "' And (Convert(int, POHdr.POType) < 20 Or Convert(int, POHdr.POType) > 30 )"
                Else
                    strSql &= " And POHdr.CompanyID = '" & strpRowID & "' "
                End If
                strSql = "Select " & strAssociateTypeID & " As id, Convert(int, null) As Parent_ID, " & _
                    " Convert(varchar(255), 'Business') As Title, Convert(varchar(255), '') As URL, " & _
                    " Convert(varchar(255), '') As Image, 0 As Sequence " & _
                    " Where 1=1 " & _
                    "           UNION               " & _
                    " Select Convert(int,Replace(fy.YearID,'-','')) + 100 As id, " & strAssociateTypeID & " As Parent_ID, fy.YearName As Title, " & _
                    " 'javascript:ListBusinessForFinYear('''+fy.pRowID+''')' As URL, " & _
                    " Convert(varchar(255), '') As Image, 10000-Convert(int,Replace(fy.YearID,'-','')) As Sequence " & _
                    " From FinancialYear fy Where fy.pRowID in (" & strSql & ") " & _
                    " Order by ID "
                dsAssoInfo = CommonFxn.GetData(strSql)
                Try
                    If dsAssoInfo.Tables(0).Select("Parent_ID is not null").Length > 0 Then
                        FrontObject.CreateC1Menu(mnuBusinessDone, dsAssoInfo.Tables(0).DefaultView())
                        mnuBusinessDone.DisplayVisible = True
                    End If
                Catch ex As Exception
                End Try
            End If
            '-----------------------------------------------

        End Sub

#Region " Associated Team Information "
        Private Sub TeamInfo()
            Dim strTeamQry As String
            Dim dsTeam As DataSet
            Dim drTeam() As DataRow


            ' -- Teams Associated ----------------------------
            strTeamQry = " Select ta.pRowID, ISNULL(ta.DeptID,'') As DeptID, ISNULL(ta.AssProdRowID,'') As ProdID, " & _
            " ta.SubTeamID, ISNULL(sth.UserName,'') as TeamName, 0 As recDirty " & _
            " From TeamAssociate ta " & _
            " Inner Join SubTeamHeader sth on sth.pRowID = ta.SubTeamID " & _
            " Where ta.AssoID = '" & strpRowID & "' and ta.AssoMainID = '" & strAssociateTypeID & "' " & _
            " Order by ta.SubTeamID "
            dsTeam = CommonFxn.GetData(strTeamQry)
            dtTeamInfo = dsTeam.Tables(0)
            ' -------------------------------------------------

            ' -- If No Team is Associated ---------------------
            strTeamDef = "" : strDisplayTeam = ""
            If dtTeamInfo.Rows.Count < 1 Then
                strTeamDef = "000"
                strDisplayTeam = "No Team Associated"
                Exit Sub
            End If
            ' -------------------------------------------------

            ' -- All Dept - All Product -----------------------
            drTeam = dtTeamInfo.Select("DeptID = '' And ProdID=''")
            If drTeam.Length > 0 Then
                strTeamDef = "100"
                strDisplayTeam = drTeam(0).Item("TeamName")
                Exit Sub
            End If
            ' -------------------------------------------------

            ' -- All Dept - Product wise ----------------------
            drTeam = dtTeamInfo.Select("DeptID = '' And ProdID <> ''", "SubTeamID")
            If drTeam.Length > 0 Then
                strTeamDef = "101"
                strDisplayTeam = GetDisplayTeamValue(drTeam)
                Exit Sub
            End If
            ' -------------------------------------------------

            ' -- Dept wise - All Product ----------------------
            drTeam = dtTeamInfo.Select("DeptID <> '' And ProdID = ''", "SubTeamID")
            If drTeam.Length > 0 Then
                strTeamDef = "110"
                strDisplayTeam = GetDisplayTeamValue(drTeam)
                ' Exit Sub
            End If
            ' -------------------------------------------------

            ' -- Dept wise - Product wise ---------------------
            drTeam = dtTeamInfo.Select("DeptID <> ''", "SubTeamID")        '  And ProdID <> ''
            If drTeam.Length > 0 Then
                strTeamDef = "111"
                strDisplayTeam = GetDisplayTeamValue(drTeam)

                ' Exit Sub
            End If
            ' -------------------------------------------------
        End Sub
        Public Function GetDisplayTeamValue(ByVal drT As DataRow()) As String
            Dim int0Loop, int0Count As Integer
            Dim str0TeamID, str0TeamDs As String

            int0Loop = 0 : int0Count = 0 : str0TeamID = "" : str0TeamDs = ""
            While int0Loop < drT.Length
                str0TeamID = drT(int0Loop).Item("SubTeamID")
                str0TeamDs &= IIf(Trim(str0TeamDs) = "", "", ", ") & drT(int0Loop).Item("TeamName")
                int0Count += 1
                Do While int0Loop < drT.Length
                    If str0TeamID <> drT(int0Loop).Item("SubTeamID") Then Exit Do
                    int0Loop += 1
                Loop
            End While
            If int0Count > 4 Then
                str0TeamDs = Format(int0Count, "##,##0") & " Team(s)"
            ElseIf Trim(str0TeamDs) = "" Then
                str0TeamDs = "0 Team"
            End If
            Return str0TeamDs
        End Function
        Public Sub TeamIntoDept()
            Dim intLoop As Integer
            Dim drD() As DataRow
            For intLoop = 0 To dtDept.Rows.Count - 1

                If InStr("__000__110__111__", "_" & strTeamDef & "_") > 0 Then
                    drD = dtTeamInfo.Select("DeptID = '" & Trim(dtDept.Rows(intLoop).Item("pRowID")) & "' And ProdID <> ''", "SubTeamID")
                    If drD.Length > 0 Then
                        dtDept.Rows(intLoop).Item("DeptTeamMode") = 1
                        dtDept.Rows(intLoop).Item("DeptTeamName") = GetDisplayTeamValue(drD)
                    Else
                        dtDept.Rows(intLoop).Item("DeptTeamMode") = 2
                        drD = dtTeamInfo.Select("DeptID = '" & Trim(dtDept.Rows(intLoop).Item("pRowID")) & "' And ProdID = ''", "SubTeamID")
                        If drD.Length > 0 Then
                            dtDept.Rows(intLoop).Item("DeptTeamID") = drD(0).Item("SubTeamID")
                            dtDept.Rows(intLoop).Item("DeptTeamName") = drD(0).Item("TeamName")
                        End If
                    End If
                End If

                If blnCommissionView And InStr("__000__110__111__", "_" & strCommDef & "_") > 0 Then
                    drD = dtCommInfo.Select("DeptID = '" & Trim(dtDept.Rows(intLoop).Item("pRowID")) & "' And ProdID <> ''", "Commissions, LeadTime")
                    If drD.Length > 0 Then
                        dtDept.Rows(intLoop).Item("DeptCommissionsMode") = 1
                        dtDept.Rows(intLoop).Item("DeptCommissionDs") = GetDisplayCommValue(drD)
                    Else
                        dtDept.Rows(intLoop).Item("DeptCommissionsMode") = 2
                        drD = dtCommInfo.Select("DeptID = '" & Trim(dtDept.Rows(intLoop).Item("pRowID")) & "' And ProdID = ''", "Commissions, LeadTime")
                        If drD.Length > 0 Then
                            dtDept.Rows(intLoop).Item("DeptCommissionsPage") = drD(0).Item("Commissions")
                            dtDept.Rows(intLoop).Item("DeptCommissionsLeadTime") = drD(0).Item("LeadTime")
                        End If
                    End If
                End If
            Next

        End Sub
#End Region

#Region " Commission Details "
        Private Sub CommisionInfo()
            Dim strCommQry As String
            Dim dsComm As DataSet
            Dim drComm() As DataRow

            ' -- Commission Associated ------------------------
            strCommQry = " Select ca.pRowID, ISNULL(ca.DeptID,'') As DeptID, ISNULL(ca.AssProdRowID,'') As ProdID, " & _
                " ca.Commissions, ca.LeadTime, 0 as recDirty " & _
                " from CommissionsAssociate ca " & _
                " Where ca.AssoID = '" & strpRowID & "' and ca.AssoMainID = '" & strAssociateTypeID & "' " & _
                " Order by ca.pRowID "
            dsComm = CommonFxn.GetData(strCommQry)
            dtCommInfo = dsComm.Tables(0)
            ' -------------------------------------------------

            ' -- If No Team is Associated ---------------------
            strCommDef = "" : strDisplayComm = ""
            If dtCommInfo.Rows.Count < 1 Then
                strCommDef = "000"
                strDisplayComm = "None"
                Exit Sub
            End If
            ' -------------------------------------------------

            ' -- All Dept - All Product -----------------------
            drComm = dtCommInfo.Select("DeptID = '' And ProdID=''")
            If drComm.Length > 0 Then
                strCommDef = "100"
                strDisplayComm = Format(drComm(0).Item("Commissions"), "#0.##") & "%" _
                    & IIf(drComm(0).Item("LeadTime") > 0, " in " & Format(drComm(0).Item("LeadTime"), "#0.##") & " day(s)", "")
                Exit Sub
            End If
            ' -------------------------------------------------

            ' -- All Dept - Product wise ----------------------
            drComm = dtCommInfo.Select("DeptID = '' And ProdID <> ''", "Commissions, LeadTime")
            If drComm.Length > 0 Then
                strCommDef = "101"
                strDisplayComm = GetDisplayCommValue(drComm)
                Exit Sub
            End If
            ' -------------------------------------------------

            ' -- Dept wise - All Product ----------------------
            drComm = dtCommInfo.Select("DeptID <> '' And ProdID = ''", "Commissions, LeadTime")
            If drComm.Length > 0 Then
                strCommDef = "110"
                strDisplayComm = GetDisplayCommValue(drComm)
                ' Exit Sub
            End If
            ' -------------------------------------------------

            ' -- Dept wise - Product wise ---------------------
            drComm = dtCommInfo.Select("DeptID <> ''", "Commissions, LeadTime")        '  And ProdID <> ''
            If drComm.Length > 0 Then
                strCommDef = "111"
                strDisplayComm = GetDisplayCommValue(drComm)
                ' Exit Sub
            End If
            ' -------------------------------------------------
        End Sub
        Public Function GetDisplayCommValue(ByVal drT As DataRow()) As String
            Dim int0Loop, int0Count, int0LeadTime As Integer
            Dim dblCommPage As Double
            Dim str0CommDs As String

            int0Loop = 0 : int0Count = 0 : dblCommPage = 0 : int0LeadTime = 0 : str0CommDs = ""
            While int0Loop < drT.Length
                dblCommPage = drT(int0Loop).Item("Commissions")
                int0LeadTime = drT(int0Loop).Item("LeadTime")

                str0CommDs = Format(dblCommPage, "#0.##") & "%" _
                    & IIf(int0LeadTime > 0, " in " & Format(int0LeadTime, "#0.##") & " day(s)", "")

                int0Count += 1
                Do While int0Loop < drT.Length
                    If dblCommPage <> drT(int0Loop).Item("Commissions") _
                                Or int0LeadTime <> drT(int0Loop).Item("LeadTime") Then Exit Do
                    int0Loop += 1
                Loop
            End While
            If int0Count > 1 Then
                str0CommDs = Format(int0Count, "##,##0") & " Rates"
            ElseIf Trim(str0CommDs) = "" Then
                str0CommDs = "None"
            End If
            Return str0CommDs
        End Function
#End Region

#Region " Business Project Details "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function LoadBusinessProject(ByVal str0AssoID As String, ByVal str0FinYrID As String, ByVal strAssoMainID As String) As String
            Dim intLoop As Integer
            Dim strQry, strBusinessProject As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")

            ' -- Load Previously Configured Audits --------------------------
            strQry = " Select ISNULL(DeptProj.DeptID,'') as DeptID, ISNULL(DeptProj.BusinessProjection,0) as BusinessProjection " & _
                " From AssoBusinessProjection DeptProj " & _
                " Where DeptProj.AssoMainID = '" & strAssoMainID & "' And DeptProj.AssoID = '" & str0AssoID & "' " & _
                "       And DeptProj.FinYrID = '" & str0FinYrID & "' " & _
                " Order By DeptProj.pRowID "
            dsAssoInfo = CommonFxn.GetData(strQry)
            If dsAssoInfo.Tables(0).Rows.Count < 1 Then Return "~"
            ' ---------------------------------------------------------------

            strBusinessProject = ""
            For intLoop = 0 To dsAssoInfo.Tables(0).Rows.Count - 1
                strBusinessProject &= IIf(Trim(strBusinessProject) = "", "", "|") _
                    & Trim(dsAssoInfo.Tables(0).Rows(intLoop).Item("DeptID")) & "~" _
                    & Format(dsAssoInfo.Tables(0).Rows(intLoop).Item("BusinessProjection"), "0.##")
            Next

            Return strBusinessProject
        End Function
#End Region

#End Region

#Region " Display Data "
        Public Sub DisplayAddressDetails()
            Dim i As Integer
            Dim strValue, strValue2, strAddrTypeDescr, strAddrDtlAnchor As String

            ' ------ Show Column Heading -----------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall'>&nbsp;Type</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderLeftWhite Bold XXSmall'>Name</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderLeftWhite Bold XXSmall'>Address</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderLeftWhite Bold XXSmall'>Communication</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderLeftWhite Bold XXSmall'>Ship To</td>")
            If intMode <> 0 Then
                Response.Write("<td align='center' valign='middle' class='silver BorderLeftWhite Bold XXSmall'>Remove")
                If dtAdd.Rows.Count > 1 Then
                    Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)' />")
                End If
                Response.Write("</td>")
            End If
            ' --------------------------------------------------------------------------

            ' ------ Show Details ------------------------------------------------------
            strValue = "" : strValue2 = "" : strAddrTypeDescr = ""
            For i = 0 To dtAdd.Rows.Count - 1
                strAddrDtlAnchor = "javascript:AddrDtlEdit(" & Chr(34) & dtAdd.Rows(i).Item("pRowID") & Chr(34) & "," & Chr(34) & dtAdd.Rows(i).Item("AddrType") & Chr(34) & ")"
                Response.Write("<tr>")

                ' Address Type
                Response.Write("<td nowrap valign=top class='BorderLeft " & IIf(strAddrTypeDescr <> Trim(dtAdd.Rows(i).Item("AddrType")) And Trim(dtAdd.Rows(i).Item("Type")) <> "", "BorderTop", "") & " " & IIf(i = dtAdd.Rows.Count - 1, "BorderBottom", "") & "'>")
                If strAddrTypeDescr <> Trim(dtAdd.Rows(i).Item("AddrType")) And Trim(dtAdd.Rows(i).Item("Type")) <> "" Then
                    Response.Write("<span class='XXSmall '>" & dtAdd.Rows(i).Item("Type") & "</span>")
                End If
                Response.Write("&nbsp;</td>")

                ' Office Name
                Response.Write("<td valign=top class='BorderLeft BorderTop " & IIf(i = dtAdd.Rows.Count - 1, "BorderBottom", "") & "'>")
                Response.Write("<a class='AncHomePage XXSmall' href='" & strAddrDtlAnchor & "'>" & IIf(Trim(dtAdd.Rows(i).Item("DisplayName")) <> "", Trim(dtAdd.Rows(i).Item("DisplayName")), "[Not defined]") & "</A>")
                Response.Write("</td>")

                ' Address
                strValue = Trim(Replace(dtAdd.Rows(i).Item("Address"), Chr(13), "<br>"))
                strValue2 = Trim(dtAdd.Rows(i).Item("City"))
                strValue2 &= IIf(strValue2 <> "" And Trim(dtAdd.Rows(i).Item("Zip")) <> "", "&nbsp;-&nbsp;", "")
                strValue2 &= Trim(dtAdd.Rows(i).Item("Zip"))
                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= strValue2
                strValue2 = Trim(dtAdd.Rows(i).Item("State"))
                strValue2 &= IIf(strValue2 <> "" And Trim(dtAdd.Rows(i).Item("CountryName")) <> "", ",&nbsp;", "")
                strValue2 &= Trim(dtAdd.Rows(i).Item("CountryName"))
                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= strValue2
                Response.Write("<td valign=top class='BorderLeft BorderTop " & IIf(i = dtAdd.Rows.Count - 1, "BorderBottom", "") & "'>")
                Response.Write("<a class='questions XXSmall' href='" & strAddrDtlAnchor & "'>" & Trim(strValue) & "</A>")
                Response.Write("</td>")

                'Communication 
                'EMail
                strValue = IIf(Trim(dtAdd.Rows(i).Item("Email")) <> "", "Email:&nbsp;", "") & Trim(dtAdd.Rows(i).Item("Email"))
                'Phone
                strValue2 = IIf(Trim(dtAdd.Rows(i).Item("CountryCode")) = "", "", IIf(Trim(dtAdd.Rows(i).Item("Phoneno1")) <> "" Or Trim(dtAdd.Rows(i).Item("Phoneno2")) <> "" Or Trim(dtAdd.Rows(i).Item("Phoneno3")) <> "" Or Trim(dtAdd.Rows(i).Item("CityCode")) <> "", Trim(dtAdd.Rows(i).Item("CountryCode")) & "-", Trim(dtAdd.Rows(i).Item("CountryCode")))) & IIf(Trim(dtAdd.Rows(i).Item("CityCode")) = "", "", IIf(Trim(dtAdd.Rows(i).Item("Phoneno1")) <> "" Or Trim(dtAdd.Rows(i).Item("Phoneno2")) <> "" Or Trim(dtAdd.Rows(i).Item("Phoneno3")) <> "", Trim(dtAdd.Rows(i).Item("CityCode")) & "-", Trim(dtAdd.Rows(i).Item("CityCode"))))
                strValue2 &= Trim(dtAdd.Rows(i).Item("Phoneno1"))
                strValue2 &= IIf(Trim(dtAdd.Rows(i).Item("Phoneno1")) <> "" And Trim(dtAdd.Rows(i).Item("Phoneno2")) <> "", "&nbsp;/&nbsp;", "")
                strValue2 &= Trim(dtAdd.Rows(i).Item("Phoneno2"))
                strValue2 &= IIf(Trim(dtAdd.Rows(i).Item("Phoneno2")) <> "" And Trim(dtAdd.Rows(i).Item("Phoneno3")) <> "", "&nbsp;/&nbsp;", "")
                strValue2 &= Trim(dtAdd.Rows(i).Item("Phoneno3"))

                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= IIf(Trim(strValue2) <> "", "Phone:&nbsp;", "") & strValue2
                'Web								
                strValue2 = Trim(dtAdd.Rows(i).Item("WebUrl"))
                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= IIf(Trim(strValue2) <> "", "Web:&nbsp;", "") & strValue2
                'Fax								
                strValue2 = Trim(dtAdd.Rows(i).Item("Fax"))
                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= IIf(Trim(strValue2) <> "", "Fax:&nbsp;", "") & strValue2
                Response.Write("<td valign=top class='BorderLeft BorderTop " & IIf(i = dtAdd.Rows.Count - 1, "BorderBottom", "") & "'>")
                Response.Write("<a class='questions XXSmall' href='" & strAddrDtlAnchor & "'>" & IIf(Trim(strValue) = "", "&nbsp;", Trim(strValue)) & "</A>")
                Response.Write("</td>")

                ' Default Ship To
                Response.Write("<td valign=center align=center class='BorderLeft BorderTop " & IIf(i = dtAdd.Rows.Count - 1, "BorderBottom", "") & "'>")
                Response.Write("<input type='checkbox' name='chkDefaultShipTo' id='chkDefaultShipTo' " _
                    & IIf(dtAdd.Rows(i).Item("DefaultShipTo") > 0, " Checked ", "") & " " _
                    & IIf(intMode > 0, "", " disabled ") & " value='" & dtAdd.Rows(i).Item("pRowId") & "' " _
                    & " style='" & IIf(Val(dtAdd.Rows(i).Item("AddrType")) < 30, "", "visibility:hidden") & "' />")
                Response.Write("</td>")

                'Remove CheckBox 
                If intMode <> 0 Then
                    Response.Write("<td valign=center align=center class='BorderLeft BorderRight BorderTop " & IIf(i = dtAdd.Rows.Count - 1, "BorderBottom", "") & "'>")
                    Response.Write("<input type='checkbox' name='chkRemAdd' id='chkRemAdd' " & IIf(dtAdd.Rows(i).Item("RemoveFlag") = 0, "", "Checked") & " value='" & dtAdd.Rows(i).Item("pRowId") & "' />")
                    Response.Write("</td>")
                End If
                Response.Write("</tr>")
                strAddrTypeDescr = Trim(dtAdd.Rows(i).Item("AddrType"))
            Next
            ' --------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
        Public Sub DisplayContactDetails()
            Dim i As Integer
            Dim strValue, strValue2, strContTypeDescr, strContDtlAnchor As String

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td class='silver Bold XXSmall' align='center' valign='middle'>&nbsp;Type</td>")
            Response.Write("<td class='silver BorderLeftWhite Bold XXSmall' align='center' valign='middle'>Name</td>")
            If intTotalLicensesBought >= 0 Then
                Response.Write("<td class='silver BorderLeftWhite Bold XXSmall' align='center' valign='middle'>Login Details</td>")
            End If
            Response.Write("<td class='silver BorderLeftWhite Bold XXSmall' align='center' valign='middle'>Communication</td>")
            Response.Write("<td class='silver BorderLeftWhite Bold XXSmall' align='center' valign='middle'>Residential Address</td>")
            Response.Write("<td class='silver BorderLeftWhite Bold XXSmall' align='center' valign='middle'>Office Address</td>")
            Response.Write("<td class='silver BorderLeftWhite Bold XXSmall' align='center' valign='middle'>Active")
            If intMode <> 0 And dtCont.Rows.Count > 1 Then
                Response.Write("<br /><input type='checkbox' name='chkContrecEnableAll' id='chkContrecEnableAll' value='1' onclick='checkAll(document.Form1.chkContrecEnable, this.checked)' />")
            End If
            Response.Write("</td>")
            If intMode <> 0 Then
                Response.Write("<td class='silver BorderLeftWhite Bold XXSmall' align='center' valign='middle'>Remove")
                If dtCont.Rows.Count > 1 Then
                    Response.Write("<br /><input type='checkbox' id='chkContAll' name='chkContAll' value='1' onclick='checkAll(document.Form1.chkRemCont, this.checked)' />")
                End If
            End If
            Response.Write("</td>")

            strValue = "" : strContTypeDescr = ""
            For i = 0 To dtCont.Rows.Count - 1
                strContDtlAnchor = "javascript:ContactDtlEdit(" & Chr(34) & dtCont.Rows(i).Item("pRowID") & Chr(34) & "," & Chr(34) & dtCont.Rows(i).Item("ContType") & Chr(34) & ")"
                Response.Write("<tr>")

                'Conatct Type
                Response.Write("<td valign=top class='BorderLeft " & IIf(strContTypeDescr <> Trim(dtCont.Rows(i).Item("ContType")) And Trim(dtCont.Rows(i).Item("Type")) <> "", "BorderTop", "") & " " & IIf(i = dtCont.Rows.Count - 1, "BorderBottom", "") & "'>")
                If strContTypeDescr <> Trim(dtCont.Rows(i).Item("ContType")) And Trim(dtCont.Rows(i).Item("Type")) <> "" Then
                    Response.Write("<span class='XXSmall'>" & dtCont.Rows(i).Item("Type") & "</span>")
                End If
                Response.Write("&nbsp;</td>")

                '-- Name Column ---------------------------------------
                Response.Write("<td valign=top class='BorderLeft BorderTop " & IIf(i = dtCont.Rows.Count - 1, "BorderBottom", "") & "'>")
                strValue = Trim(Replace(dtCont.Rows(i).Item("DisplayName"), Chr(13), "<br>"))
                strValue2 = Trim(dtCont.Rows(i).Item("Designation"))
                strValue2 &= IIf(strValue2 <> "" And Trim(dtCont.Rows(i).Item("Designation")) <> "", "", "")
                strValue2 &= IIf(Trim(dtCont.Rows(i).Item("Department")) <> "", "&nbsp;-&nbsp;" + Trim(dtCont.Rows(i).Item("Department")), "")

                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= strValue2

                Response.Write("<a class='AncHomePage XXSmall' href='" & strContDtlAnchor & "'>" & Trim(strValue) & "&nbsp;</A>")
                Response.Write("</td>")

                '--- Login Details ------------------------------------
                If intTotalLicensesBought >= 0 Then
                    Response.Write("<td valign=top class='BorderLeft BorderTop " & IIf(i = dtCont.Rows.Count - 1, "BorderBottom", "") & "'>")
                    If Trim(dtCont.Rows(i).Item("LoginName")) <> "" Then
                        strValue = Trim(CommonFxn.DecrypStr("", dtCont.Rows(i).Item("LoginName"), 50))
                        If dtCont.Rows(i).Item("LoginEnable") = 0 Then
                            strValue &= "<br /><span class='ErrorMessage NinePX'>Deactivated</span>&nbsp;"
                        ElseIf Not IsDBNull(dtCont.Rows(i).Item("LoginLeaseTill")) Then
                            strValue &= "<br /><span class='NinePX'>Lease Till: " & CommonFxn.DateCheck.DateToString(dtCont.Rows(i).Item("LoginLeaseTill"), intDtFormat, True, False) & "</span>"
                            If dtCont.Rows(i).Item("IsLeaseExpired") > 0 Then strValue &= "&nbsp;<sup class='ErrorMessage Bold'>Expired</sup>&nbsp;"
                        End If
                        Response.Write("<a class='questions XXSmall' href='javascript:CallForm(" & Chr(34) & "USERENTRY" & Chr(34) & ", " _
                            & " " & Chr(34) & Trim(dtCont.Rows(i).Item("LoginID")) & Chr(34) & ", " _
                            & " " & Chr(34) & Val(strAssociateTypeID) & Chr(34) & ", " _
                            & " " & Chr(34) & Trim(dtCont.Rows(i).Item("pRowID")) & Chr(34) & ")'>" & IIf(Trim(strValue) = "", "&nbsp;", Trim(strValue)) & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")
                End If

                '--- Communication Column -----------------------------
                'EMail
                strValue = IIf(Trim(dtCont.Rows(i).Item("Email")) <> "", "Email:&nbsp;", "") & Trim(dtCont.Rows(i).Item("Email"))

                'Direct No								
                strValue2 = Trim(dtCont.Rows(i).Item("DirectNo")) & IIf(Trim(dtCont.Rows(i).Item("Extension")) <> "", "x", "") & IIf(Trim(dtCont.Rows(i).Item("Extension")) <> "", Trim(dtCont.Rows(i).Item("Extension")), "")
                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br />", "")
                strValue &= IIf(Trim(strValue2) <> "", "Direct No:&nbsp;", "") & strValue2

                'Phone
                strValue2 = IIf(Trim(dtCont.Rows(i).Item("CountryCode")) = "", "", IIf(Trim(dtCont.Rows(i).Item("Phoneno1")) <> "" Or Trim(dtCont.Rows(i).Item("Phoneno2")) <> "" Or Trim(dtCont.Rows(i).Item("Phoneno3")) <> "" Or Trim(dtCont.Rows(i).Item("CityCode")) <> "", Trim(dtCont.Rows(i).Item("CountryCode")) & "-", Trim(dtCont.Rows(i).Item("CountryCode")))) & IIf(Trim(dtCont.Rows(i).Item("CityCode")) = "", "", IIf(Trim(dtCont.Rows(i).Item("Phoneno1")) <> "" Or Trim(dtCont.Rows(i).Item("Phoneno2")) <> "" Or Trim(dtCont.Rows(i).Item("Phoneno3")) <> "", Trim(dtCont.Rows(i).Item("CityCode")) & "-", Trim(dtCont.Rows(i).Item("CityCode"))))
                strValue2 &= Trim(dtCont.Rows(i).Item("Phoneno1"))
                strValue2 &= IIf(Trim(dtCont.Rows(i).Item("Phoneno1")) <> "" And Trim(dtCont.Rows(i).Item("Phoneno2")) <> "", "&nbsp;/&nbsp;", "")
                strValue2 &= Trim(dtCont.Rows(i).Item("Phoneno2"))
                strValue2 &= IIf(Trim(dtCont.Rows(i).Item("Phoneno2")) <> "" And Trim(dtCont.Rows(i).Item("Phoneno3")) <> "", "&nbsp;/&nbsp;", "")
                strValue2 &= Trim(dtCont.Rows(i).Item("Phoneno3"))

                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= IIf(Trim(strValue2) <> "", "Phone:&nbsp;", "") & strValue2
                'Web								
                strValue2 = Trim(dtCont.Rows(i).Item("WebUrl"))
                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= IIf(Trim(strValue2) <> "", "Web:&nbsp;", "") & strValue2
                'Fax								
                strValue2 = Trim(dtCont.Rows(i).Item("Fax"))
                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= IIf(Trim(strValue2) <> "", "Fax:&nbsp;", "") & strValue2

                Response.Write("<td valign=top class='BorderLeft BorderTop " & IIf(i = dtCont.Rows.Count - 1, "BorderBottom", "") & "'>")
                Response.Write("<a class='questions XXSmall' href='" & strContDtlAnchor & "'>" & IIf(Trim(strValue) = "", "&nbsp;", Trim(strValue)) & "</A>")
                Response.Write("</td>")

                '-- Address Column ---------------------------------------
                Response.Write("<td valign=top class='BorderLeft BorderTop BorderRight " & IIf(i = dtCont.Rows.Count - 1, "BorderBottom", "") & "'>")
                strValue = Trim(Replace(dtCont.Rows(i).Item("ResiAddress"), Chr(13), "<br>"))
                strValue2 = Trim(dtCont.Rows(i).Item("City"))
                strValue2 &= IIf(strValue2 <> "" And Trim(dtCont.Rows(i).Item("Zip")) <> "", "&nbsp;-&nbsp;", "")
                strValue2 &= Trim(dtCont.Rows(i).Item("Zip"))
                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= strValue2
                strValue2 = Trim(dtCont.Rows(i).Item("State"))
                strValue2 &= IIf(strValue2 <> "" And Trim(dtCont.Rows(i).Item("CountryName")) <> "", ",&nbsp;", "")
                strValue2 &= Trim(dtCont.Rows(i).Item("CountryName"))
                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= strValue2

                Response.Write("<a class='questions XXSmall' href='" & strContDtlAnchor & "'>" & Trim(strValue) & "&nbsp;</A>")
                Response.Write("</td>")

                ' Office address
                Response.Write("<td valign=top class='BorderLeft BorderTop BorderRight " & IIf(i = dtCont.Rows.Count - 1, "BorderBottom", "") & "'>")
                strValue = Trim(Replace(dtCont.Rows(i).Item("OfficeName"), Chr(13), "<br>")) & "<br>"
                strValue &= Trim(Replace(dtCont.Rows(i).Item("OfficeAddress"), Chr(13), "<br>"))
                strValue2 = Trim(dtCont.Rows(i).Item("OfficeCity"))
                strValue2 &= IIf(strValue2 <> "" And Trim(dtCont.Rows(i).Item("OfficeZIP")) <> "", "&nbsp;-&nbsp;", "")
                strValue2 &= Trim(dtCont.Rows(i).Item("OfficeZIP"))
                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= strValue2
                strValue2 = Trim(dtCont.Rows(i).Item("OfficeState"))
                strValue2 &= IIf(strValue2 <> "" And Trim(dtCont.Rows(i).Item("OfficeCountry")) <> "", ",&nbsp;", "")
                strValue2 &= Trim(dtCont.Rows(i).Item("OfficeCountry"))
                strValue &= IIf(strValue <> "" And strValue2 <> "", "<br>", "")
                strValue &= strValue2
                Response.Write("<a class='questions XXSmall' href='" & strContDtlAnchor & "'>" & Trim(strValue) & "&nbsp;</A>")
                Response.Write("</td>")


                '--- Active ----------------------------------
                Response.Write("<td valign=top align=center class='BorderRight BorderTop " & IIf(i = dtCont.Rows.Count - 1, "BorderBottom", "") & "'>")
                Response.Write("<input type='checkbox' name='chkContrecEnable' id='chkContrecEnable' " & IIf(dtCont.Rows(i).Item("recEnable") = 0, "", "Checked") & " value='" & dtCont.Rows(i).Item("pRowId") & "' " & IIf(intMode > 0, "", "disable") & " />")
                Response.Write("</td>")
                '--- Remove CheckBox -------------------------
                If intMode <> 0 Then
                    Response.Write("<td valign=top align=center class='BorderRight BorderTop " & IIf(i = dtCont.Rows.Count - 1, "BorderBottom", "") & "'>")
                    Response.Write("<input type='checkbox' name='chkRemCont' id='chkRemCont' " & IIf(dtCont.Rows(i).Item("RemoveFlag") = 0, "", "Checked") & " value='" & dtCont.Rows(i).Item("pRowId") & "'>")
                    Response.Write("</td>")
                End If
                Response.Write("</tr>")
                strContTypeDescr = Trim(dtCont.Rows(i).Item("ContType"))
            Next
            Response.Write("</table>")
        End Sub
        Public Sub DisplayProducts()
            If InStr("__01__02__", strAssociateTypeID) < 1 Then Exit Sub
            If dtHdr.Rows(0).Item("pRowID") = "" Then Exit Sub
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Product")
            '================= Product Table =======================================================
            Response.Write("<table name='exHdrProduct' id='exHdrProduct' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Product" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgProduct' id='exImgProduct' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Product' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Product" & Chr(34) & ")'>Products")
            If dtProduct.Rows.Count > 0 Then Response.Write(" [" & Format(dtProduct.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            ' Response.Write("<a id='Product' class='questions Bold SmallCaps' href='#Top'>Products</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' id='exProduct' name='exProduct' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("<input type='button' name='btnProduct_AddRow' id='btnProduct_AddRow' onclick='Product_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdProduct_AddRowDs' id='hdProduct_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdProduct_AddRowID' id='hdProduct_AddRowID' />")
            Response.Write("<input type='hidden' name='hdProduct_Save' id='hdProduct_Save' />")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            If intMode <> 0 Then
                Response.Write("<input id='btnAddProduct' name='btnAddProduct' class='InputButton AncHomePage' type='button' value='Add' onclick='javascript:Product_Add()' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Product" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exProduct' name='exProduct' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='Product_Table' name='Product_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End Product Table =======================================================
        End Sub
        Public Sub DisplayCustomerDepartment()
            If InStr("__01__", strAssociateTypeID) < 1 Then Exit Sub
            If dtHdr.Rows(0).Item("pRowID") = "" Then Exit Sub
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Department")
            '================= Department Table ====================================================
            Response.Write("<table name='exHdrDepartment' id='exHdrDepartment' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Department" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgDepartment' id='exImgDepartment' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            ' Response.Write("&nbsp;<a id ='Department' class='questions Bold SmallCaps' href='#Top'>Departments")
            Response.Write("&nbsp;<a id='Department' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Department" & Chr(34) & ")'>Departments")
            If dtDept.Rows.Count > 0 Then Response.Write(" [" & Format(dtDept.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")
            Response.Write("<td nowrap id='exDepartment' name='exDepartment' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'Response.Write("<input id='hdDeptIDDtl' type='text' name='hdDeptIDDtl' style='WIDTH: 0px; HEIGHT: 0px' onfocus='AddDeptItem()' />")
            'Response.Write("<input id='hdDID' type='hidden' name='hdDID' />")
            Response.Write("<input type='button' name='btnDepartment_AddRow' id='btnDepartment_AddRow' onclick='Department_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdDepartment_AddRowDs' id='hdDepartment_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdDepartment_AddRowID' id='hdDepartment_AddRowID' />")
            Response.Write("<input type='hidden' name='hdDepartment_Save' id='hdDepartment_Save' />")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            If intMode <> 0 Then
                Response.Write("<input id='btnAddDept' class='InputButton AncHomePage' type='button' value='Add' onclick='javascript:Department_Add()' name='btnAddDept' />")
                If Trim(dtHdr.Rows(0)("VirtualDeptID")) = "" AndAlso (blnCommissionSetting OrElse Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~07~03")) > 0) Then
                    Response.Write("&nbsp;|&nbsp;")
                    Response.Write("<input id='btnAddVirtualDept' class='InputButton AncHomePage' type='button' value='Define Taxes & Commission For Customer' onclick='javascript:Department_AddVirtualDepartment()' name='btnAddVirtualDept' />")
                End If
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Department" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exDepartment' name='exDepartment' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='Department_Table' name='Department_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Department Table ==============================================
        End Sub
        Public Sub DisplayDivisions()
            If InStr("__02__21__91__", strAssociateTypeID) > 0 Then Exit Sub
            If dtHdr.Rows(0).Item("pRowID") = "" Then Exit Sub
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Division")
            '================= Division Table =======================================================
            Response.Write("<table name='exHdrDivision' id='exHdrDivision' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Division" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgDivision' id='exImgDivision' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Division' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Division" & Chr(34) & ")'>Associated Divisions")
            If dtDivision.Rows.Count > 0 Then Response.Write(" [" & Format(dtDivision.Select("IsSelected>0").Length, "##,##0") & " of " & Format(dtDivision.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='hidden' name='hdDivision_Save' id='hdDivision_Save' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Division" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exDivision' name='exDivision' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            DisplayDivisionList()
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End Division Table =======================================================
        End Sub
        Private Sub DisplayDivisionList()
            Dim iLoop As Integer
            Response.Write("<table id='DivisionList_Table' id='DivisionList_Table' cellspacing='0' cellpadding='1' width='100%' border='0'>")

            For iLoop = 0 To dtDivision.Rows.Count - 1
                If Val(dtDivision.Rows(iLoop).Item("IsSelected")) < 1 And intMode < 1 Then Continue For

                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop questext2'>&nbsp;" & (iLoop + 1) & ".</td>")

                ' Checkbox 
                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderTop questext2'>&nbsp;")
                Response.Write("<input type='checkbox' id='chkDivisionInclude_" & iLoop & "' name='chkDivisionInclude_" & iLoop & "' " _
                    & " " & IIf(Val(dtDivision.Rows(iLoop).Item("IsSelected")) > 0, " checked ", "") & " " _
                    & " " & IIf(intMode > 0, "", " disabled ") & " value='" & Trim(dtDivision.Rows(iLoop).Item("TeamID")) & "' />")
                Response.Write("&nbsp;</td>")

                ' Team Name 
                Response.Write("<td nowrap width='48%' align='left' valign='middle' class='BorderTop questext2'>")
                If intMode > 0 Then
                    Response.Write("<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkDivisionInclude_" & iLoop & "" & Chr(34) & ")'>")
                    Response.Write("<input type='hidden' id='hdAssoDivisionID_" & iLoop & "' name='hdAssoDivisionID_" & iLoop & "' value='" & Trim(dtDivision.Rows(iLoop).Item("TeamID")) & "') />")
                End If

                Response.Write("" & Trim(dtDivision.Rows(iLoop).Item("TeamDescr")) & "</a>&nbsp;</td>")

                ' Coordinator
                Response.Write("<td nowrap width='50%' align='left' valign='middle' class='BorderTop questext2'>")
                Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "TEAME" & Chr(34) & "," & Chr(34) & Trim(dtDivision.Rows(iLoop).Item("TeamID")) & Chr(34) & ")'>")
                Response.Write("" & Trim(dtDivision.Rows(iLoop).Item("CoUserName")) & "</a>&nbsp;</td>")

                Response.Write("</tr>")

            Next

            Response.Write("</table>")

        End Sub
        Public Sub DisplayRolesNResponsibilities()
            If Trim(dtHdr.Rows(0).Item("pRowID")) = "" Or InStr("__01__02__21__", strAssociateTypeID) < 1 Then Exit Sub

            Dim strRRQty As String
            Dim dtRR As DataTable
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "RolesNResponsibilities")

            '================= Load Roles & Responsibilities =======================================================
            strRRQty = " Select ISNULL(acr.AssoDeptID,'') As AssoDeptID, ISNULL(gdDept.MainDescr,'') As AssoDeptDescr, " & _
                " acr.RoleID, ISNULL(ur.SubDescr,sys.SubDescr) As RoleDescr, sys.AddOnInfo As RoleOrderBy, " & _
                " acr.AssoContactID, c.DisplayName As AssoContactDescr, c.ContType As AssoContactType, ISNULL(ld.LoginName,'') As LoginName, " & _
                " LoginEnable = (Case When ISNULL(ld.recEnable,0) = 1 And c.recEnable = 1 And DateDiff(d, ld.LeaseTill, getDate()) <= 0 Then 1 Else 0 End) " & _
                " From AssoContactRoles acr " & _
                " Left Join AssoDepartment asd On asd.pRowID = acr.AssoDeptID " & _
                " Left Join GenMst gdDept On gdDept.GenID='315' And gdDept.pGenRowID = asd.DeptID " & _
                " Inner Join sysData22 sys on sys.GenID='35' And sys.MainID = '01' And sys.SubID = acr.RoleID " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                " Inner Join AssoContact c On c.AssoID = acr.AssoID And c.pRowID=acr.AssoContactID " & _
                " Left outer join UserMaster ld On ld.fContactID = c.AssoID And ld.fCommunityID = c.pRowID " & _
                " Where acr.AssoID = '" & strpRowID & "' " & _
                " Order by AssoDeptDescr, sys.AddOnInfo, acr.RoleID, AssoContactDescr "
            dtRR = CommonFxn.GetData(strRRQty).Tables(0)
            '=======================================================================================================


            '================= Display Roles & Responsibilities ====================================================
            Response.Write("<table name='exHdrRolesNResponsibilities' id='exHdrRolesNResponsibilities' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "RolesNResponsibilities" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgRolesNResponsibilities' id='exImgRolesNResponsibilities' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='RolesNResponsibilities' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "RolesNResponsibilities" & Chr(34) & ")'>")
            Response.Write("Roles & Responsibilities")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "RolesNResponsibilities" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exRolesNResponsibilities' id='exRolesNResponsibilities' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            DisplayRoleMatrix(dtRR)
            Response.Write("</table>")
            Response.Write("</td></tr>")

            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")

            '=======================================================================================================
        End Sub
        Private Sub DisplayRoleMatrix(ByVal dtR As DataTable)
            Dim intRRLoop As Integer
            Dim strL0ID, strL1ID As String

            intRRLoop = 0
            While intRRLoop < dtR.Rows.Count
                strL0ID = Trim(dtR.Rows(intRRLoop).Item("AssoDeptID"))

                ' --- Put Department Row ------------------------------------
                If Trim(strL0ID) <> "" Then
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='bg1'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='bg1'>")
                    Response.Write("&nbsp;<img style='cursor: pointer' " & _
                            " onclick='ShowTree(" & Chr(34) & "RolesNResponsibilities" & strL0ID & Chr(34) & ")' " & _
                            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                    & "/sysImages/plus.gif' " & _
                            " name='exImgRolesNResponsibilities" & strL0ID & "' id='exImgRolesNResponsibilities" & strL0ID & "' />")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td colspan='4' width='98%' align='left' valign='middle' class='bg1 questions'>")
                    Response.Write("&nbsp;<a class='questions Bold' href='javascript:ShowTree(" & Chr(34) & "RolesNResponsibilities" & strL0ID & "" & Chr(34) & ")'>")
                    Response.Write("" & Trim(dtR.Rows(intRRLoop).Item("AssoDeptDescr")) & "</a>&nbsp;")
                    Response.Write("</td>")
                    Response.Write("</tr>")

                    Response.Write("<tr name='exRolesNResponsibilities" & strL0ID & "' id='exRolesNResponsibilities" & strL0ID & "' style='display: none'>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='bg1'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='bg1'>&nbsp;</td>")
                    Response.Write("<td colspan='4' width='98%' class='yellow'>")
                    Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                End If
                ' --- End Department Row ------------------------------------

                Do While intRRLoop < dtR.Rows.Count
                    If strL0ID <> Trim(dtR.Rows(intRRLoop).Item("AssoDeptID")) Then Exit Do
                    strL1ID = Trim(dtR.Rows(intRRLoop).Item("RoleID"))

                    ' --- Put Role Row --------------------------------------
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='yellow'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='yellow'>")
                    Response.Write("&nbsp;<img style='cursor: pointer' " & _
                            " onclick='ShowTree(" & Chr(34) & "RolesNResponsibilities" & strL0ID & strL1ID & Chr(34) & ")' " & _
                            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                    & "/sysImages/plus.gif' " & _
                            " name='exImgRolesNResponsibilities" & strL0ID & strL1ID & "' id='exImgRolesNResponsibilities" & strL0ID & strL1ID & "' />")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td colspan='4' width='98%' align='left' valign='middle' class='yellow questions'>")
                    Response.Write("&nbsp;<a class='questions' href='javascript:ShowTree(" & Chr(34) & "RolesNResponsibilities" & strL0ID & strL1ID & "" & Chr(34) & ")'>")
                    Response.Write("" & Trim(dtR.Rows(intRRLoop).Item("RoleDescr")) & "</a>&nbsp;")
                    Response.Write("</td>")
                    Response.Write("</tr>")

                    Response.Write("<tr name='exRolesNResponsibilities" & strL0ID & strL1ID & "' id='exRolesNResponsibilities" & strL0ID & strL1ID & "' style='display: none'>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='yellow'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='yellow'>&nbsp;</td>")
                    Response.Write("<td colspan='4' width='98%' class='white'>")
                    Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                    ' --- End Role Row --------------------------------------

                    While intRRLoop < dtR.Rows.Count
                        If strL0ID <> Trim(dtR.Rows(intRRLoop).Item("AssoDeptID")) Or strL1ID <> Trim(dtR.Rows(intRRLoop).Item("RoleID")) Then Exit While

                        ' --- Put Contact Row -------------------------------
                        Response.Write("<tr>")
                        Response.Write("<td nowrap width='1%' align='right' valign='middle' class='white'>&nbsp;&nbsp;&nbsp;</td>")
                        Response.Write("<td colspan='5' width='98%' align='left' valign='middle' class='questions'>")
                        Response.Write("&nbsp;<a class='questions' href='javascript:ContactDtlEdit(" & Chr(34) & dtR.Rows(intRRLoop).Item("AssoContactID") & Chr(34) & "," & Chr(34) & dtR.Rows(intRRLoop).Item("AssoContactType") & Chr(34) & ")'>")
                        Response.Write("" & Trim(dtR.Rows(intRRLoop).Item("AssoContactDescr")) & "</a>&nbsp;")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        ' --- End Contact Row -------------------------------

                        intRRLoop += 1
                    End While
                    ' --- Put Role Row --------------------------------------
                    Response.Write("</table></td></tr>")
                    ' --- End Role Row --------------------------------------
                Loop
                ' --- Put Department Row ------------------------------------
                If Trim(strL0ID) <> "" Then
                    Response.Write("</table></td></tr>")
                End If
                ' --- End Department Row ------------------------------------

            End While
        End Sub

        Public Sub DisplayCustomerPenalties()
            If InStr("__01__", strAssociateTypeID) < 1 Then Exit Sub
            If dtHdr.Rows(0).Item("pRowID") = "" Then Exit Sub
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Penalties")
            '================= Penalties Table ========================================================
            Response.Write("<table name='exHdrPenalties' id='exHdrPenalties' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='160px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Penalties" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPenalties' id='exImgPenalties' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Penalties' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Penalties" & Chr(34) & ")'>Delay Penalties")
            If dtPenalties.Rows.Count > 0 Then Response.Write(" [" & Format(dtPenalties.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input id='hdAssoPenalties_Save' name='hdAssoPenalties_Save' type='hidden' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' name='exPenalties' id='exPenalties' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            If intMode <> 0 Then
                Response.Write("<input id='btnAddPenalties' class='InputButton AncHomePage' type='button' value='Add' onclick='javascript:AssoPenalties_Add()' name='btnAddPenalties' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Penalties" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exPenalties' id='exPenalties' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='AssoPenalties_Table' name='AssoPenalties_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Penalties Table ==================================================
        End Sub
        Public Sub DisplayCustomerCompliance()
            If InStr("__01__", strAssociateTypeID) < 1 Then Exit Sub
            If dtHdr.Rows(0).Item("pRowID") = "" Then Exit Sub
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "CustCompliance")
            '================= Custtomer Compliance Table ==========================================
            Response.Write("<table name='exHdrCustCompliance' id='exHdrCustCompliance' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='480px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "CustCompliance" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgCustCompliance' id='exImgCustCompliance' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver' >")
            Response.Write("&nbsp;<a id='Compliance' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "CustCompliance" & Chr(34) & ")'>Compliance")
            If dtCustCompliance.Rows.Count > 0 Then Response.Write(" [" & Format(dtCustCompliance.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='button' name='btnCompliance_AddRow' id='btnCompliance_AddRow' onclick='Compliance_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdCompliance_AddRowDs' id='hdCompliance_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdCompliance_AddRowID' id='hdCompliance_AddRowID' />")
            Response.Write("<input type='hidden' name='hdCompliance_Save' id='hdCompliance_Save' />")
            Response.Write("</td>")
            Response.Write("<td nowrap name='exCustCompliance' id='exCustCompliance' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            If intMode <> 0 Then
                Response.Write("<input type='button' id='btnCompliance_AddCompliance' name='btnCompliance_AddCompliance' value='Add' onclick='Compliance_AddCompliance()' class='InputButton AncHomePage' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "CustCompliance" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exCustCompliance' id='exCustCompliance' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table name='Compliance_Table' ID='Compliance_Table' width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Custtomer Compliance Table ====================================
        End Sub
        Public Sub DisplayLiasionAgencyRoles()
            If InStr("__21__", strAssociateTypeID) < 1 Then Exit Sub
            If dtHdr.Rows(0).Item("pRowID") = "" Then Exit Sub
            Dim intRoleLoop As Integer
            Dim strAllianceTypeID As String
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Roles")
            '================= Roles Table =======================================================
            Response.Write("<table name='exHdrRoles' id='exHdrRoles' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Roles" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgRoles' id='exImgRoles' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Roles' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Roles" & Chr(34) & ")'>")
            Response.Write("Liasion Ageny's Roles")
            ' If dtRoles.Rows.Count > 0 Then Response.Write(" [" & Format(dtRoles.Select("IsSelected>0").Length, "##,##0") & " of " & Format(dtRoles.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Roles" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exRoles' name='exRoles' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver white'>")
            Response.Write("<table width='100%' cellpadding='2' cellspacing='0' border='0'>")

            For intRoleLoop = 0 To dtAlliances.Rows.Count - 1

                strAllianceTypeID = Trim(dtAlliances.Rows(intRoleLoop).Item("AllianceTypeID"))
                If intRoleLoop Mod 3 = 0 Then Response.Write("<tr>")
                Response.Write("<td width='1%' align='right' valign='top' class=''>")
                Response.Write("<input type='checkbox' name='chkAllianceRole" & strAllianceTypeID & "' id='chkAllianceRole" & strAllianceTypeID & "' " _
                    & " value='1' " _
                    & " " & IIf(Val(Mid(dtHdr.Rows(0).Item("Roles"), Val(strAllianceTypeID), 1)) > 0, " checked ", "") & " " _
                    & " " & IIf(intMode > 0, "", " disabled") & " />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='top' class='BorderBottom'>")
                Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkAllianceRole" & strAllianceTypeID & ")'>" _
                    & Trim(dtAlliances.Rows(intRoleLoop).Item("AllianceTypeDs")) & "</a>")
                Response.Write("</td>")

                If intRoleLoop Mod 3 = 2 Then Response.Write("</tr>")
            Next


            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End Roles Table =======================================================
        End Sub

        Public Sub DisplayVendorClientDetails()
            If InStr("__02__", strAssociateTypeID) < 1 Then Exit Sub
            If dtHdr.Rows(0).Item("pRowID") = "" Then Exit Sub
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "VendorClients")
            '================= Vendor Clients Table ================================================
            Response.Write("<table name='exHdrVendorClients' id='exHdrVendorClients' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='480px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "VendorClients" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgVendorClients' id='exImgVendorClients' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver' >")
            Response.Write("&nbsp;<a id='MainClient' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VendorClients" & Chr(34) & ")'>Clients")
            If dtVendor.Rows.Count > 0 Then Response.Write(" [" & Format(dtVendor.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input id='hdVendorDetails_Save' name='hdVendorDetails_Save' type='hidden' />")
            Response.Write("</td>")
            Response.Write("<td nowrap name='exVendorClients' id='exVendorClients' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            If intMode <> 0 Then
                Response.Write("<input id='btnAddVDetails' class='InputButton AncHomePage' type='button' value='Add' onclick='javascript:VendorDetails_Add()' name='btnAddVDetails' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "VendorClients" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exVendorClients' id='exVendorClients' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='VendorDetails_Table' name='VendorDetails_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Vendor Clients Table ==========================================
        End Sub
        Public Sub DisplayLinks()
            Dim i As Integer
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='10%' class='silver Bold XXSmall' align='center' valign='middle'>&nbsp;Type</td>")
            Response.Write("<td width='90%' class='silver BorderLeftWhite Bold XXSmall' align='center' valign='middle'>Web Url</td>")
            For i = 0 To dtAssoLink.Rows.Count - 1
                Response.Write("<tr>")

                'Type
                Response.Write("<td nowrap valign=top class='BorderLeft BorderTop'>")
                Response.Write("<span class='XXSmall'>" & dtAssoLink.Rows(i).Item("LinkTypeDescr") & "</span>")
                Response.Write("&nbsp;</td>")

                'Web Url
                Response.Write("<td valign=top class='BorderLeft BorderTop'>")
                Response.Write("<input type='text' id='txtLink' name='txtLink' maxLength='150'  value='" & Replace(dtAssoLink.Rows(i).Item("Link"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questions' style='width:100%' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            Next


            Response.Write("<tr>")
            Response.Write("<td nowrap valign=top class='BorderTop'>&nbsp;</td>")
            Response.Write("<td valign=top class='BorderTop NinePx'>")
            Response.Write("Use '##NO##' for various numbers to be passed to the linked sites.")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub
        Public Sub DisplayUDPs()
            ' If InStr("__01__02__", strAssociateTypeID) < 1 Then Exit Sub
            If dtHdr.Rows(0).Item("pRowID") = "" Then Exit Sub
            Dim strValue As String
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "UDPs")
            '================= UDPs Table ==========================================================
            Response.Write("<table name='exHdrUDPs' id='exHdrUDPs' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "UDPs" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgUDPs' id='exImgUDPs' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver' >")
            Response.Write("&nbsp;<a id='UDPs' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "UDPs" & Chr(34) & ")'>User Defined Values")
            Response.Write("</a></td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>&nbsp;")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "UDPs" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exUDPs' id='exUDPs' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                "/UDPs/UDPEntry.aspx?OptionID=" & strOptionID & "&ContextID=" & strpRowID & "&ContextType=" & Trim(strAssociateTypeID) & "&ContextString=" & Replace(Trim(dtHdr.Rows(0).Item("DisplayName")), "'", "&#39;") & "&Mode=" & intMode & "&ParentID=1"
            Response.Write("<iframe id='idudpframe' name='idudpframe' src='" & strValue & "' scrolling='yes' height='245' width='100%' frameBorder='no'></iframe>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - UDPs Table ====================================================
        End Sub

        Public Sub DisplayAssoMachineInfo()
            If dtHdr.Rows(0).Item("pRowID") = "" OrElse InStr("__02__", strAssociateTypeID) < 1 OrElse IsNothing(dtAssoMachineInfo) Then Exit Sub
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "AssoMachineInfo")
            '================= Asso Machine Info Table =============================================
            Response.Write("<table name='exHdrAssoMachineInfo' id='exHdrAssoMachineInfo' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='300px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "AssoMachineInfo" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgAssoMachineInfo' id='exImgAssoMachineInfo' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ancAssoMachineInfo' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "AssoMachineInfo" & Chr(34) & ")'>Machine Details")
            If dtAssoMachineInfo.Rows.Count > 0 Then Response.Write(" [" & Format(dtAssoMachineInfo.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")
            Response.Write("<td nowrap width='1%' name='exAssoMachineInfo' id='exAssoMachineInfo' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' align='right' valign='middle' class='BorderTopSilver'>&nbsp;")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            If intMode > 0 Then
                Response.Write("<input type='button' name='btnAssoMachineInfoAdd' id='btnAssoMachineInfoAdd' class='InputButton AncHomePage' value='Add' onclick='javascript:AssoMachineInfo_Add()' />")
            End If
            Response.Write("<input type='hidden' id='hdAssoMachineInfo_Save' name='hdAssoMachineInfo_Save' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "AssoMachineInfo" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exAssoMachineInfo' id='exAssoMachineInfo' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='AssoMachineInfo_Table' name='AssoMachineInfo_Table'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - AssoMachineInfo Table =========================================
        End Sub

        Public Sub DisplayRemarks()
            ' If InStr("__01__02__", strAssociateTypeID) < 1 Then Exit Sub
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Remarks")
            '================= Remarks =============================================================
            Response.Write("<table name='exHdrRemarks' id='exHdrRemarks' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Remarks" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgRemarks' id='exImgRemarks' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Remarks' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Remarks" & Chr(34) & ")'>Remarks")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Remarks" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exRemarks' id='exRemarks' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' style='padding-right:6px;' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<textarea id='txtRemarks' name='txtRemarks' tabindex='18' cols='60' rows='4' class='inputNoBorder' style='width:100%' onblur='javascript:CheckTextAreaLength(this,1000)' " & IIf(intMode = 0, " readOnly ", "") & ">" & Replace(Trim(dtHdr.Rows(0).Item("Remarks")), "'", "&#39;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Remarks =======================================================
        End Sub
#End Region

#Region " Save Profile "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim Qry As String
            Dim blnHdrDirty, blnDivisionDetail, blnProductDetail, blnVenorDetail As Boolean
            Dim blnNominatedAllianceDetails, blnDelayPenaltiesDetail, blnDeptDetail, blnComplianceDetail, blnAssoTeamInfo, blnAssoLinks, blnAssoCommInfo, blnAssoMachineInfo As Boolean

            ' -- Get Form Values to Datatables --------------------------
            blnHdrDirty = GetAssoHeader()
            blnProductDetail = GetProductDetails()
            blnNominatedAllianceDetails = GetNominatedAllianceDetails()
            If strAssociateTypeID = "01" Then
                blnDelayPenaltiesDetail = GetDelayPenalties()
                blnDeptDetail = GetDepartmentDetails()
                blnComplianceDetail = GetComplianceDetails()
                blnAssoLinks = GetAssoLinks()
            ElseIf strAssociateTypeID = "02" Then
                blnVenorDetail = GetVendorsMainClientsDetails()
            End If

            If InStr("__01__02__", "_" & strAssociateTypeID & "_") > 0 Then
                blnAssoTeamInfo = GetAssoTeamInfo()
                blnAssoCommInfo = GetAssoCommissionInfo()
            End If
            If InStr("__02__21__91__", "_" & strAssociateTypeID & "_") <= 0 Then
                blnDivisionDetail = GetDivisionDetails()
            End If

            If strAssociateTypeID = "02" Then blnAssoMachineInfo = GetAssoMachineInfo()
            ' -----------------------------------------------------------

            ' -- Server side Validations ----------------------------
            Qry = " Select Name from AssoHeader " & _
                " Where pRowID <> '" & strpRowID & "' " & _
                "       And AssociateTypeID = '" & Trim(strAssociateTypeID) & "' " & _
                "       And DisplayName = '" & Replace(dtHdr.Rows(0).Item("DisplayName"), "'", "''") & "' "
            dsAssoInfo = CommonFxn.GetData(Qry)

            If dsAssoInfo.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Display Name already exists for " & dsAssoInfo.Tables(0).Rows(0).Item("Name") & " !")
                Exit Sub
            End If
            ' -------------------------------------------------------

            ' -- Save DataTable to Database -------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Save Header Information --------------------------------
            If Not SaveAssoHeader(blnHdrDirty) Then Exit Sub
            ' SaveAssoGroup()

            If blnProductDetail Then If Not SaveProductDetails() Then Exit Sub
            If blnNominatedAllianceDetails Then If Not SaveNominatedAllianceDetails() Then Exit Sub
            If strAssociateTypeID = "01" Then
                If Not SaveAssoBusinessProjectionInfo(strFinYearID) Then Exit Sub
                If blnDelayPenaltiesDetail Then If Not SaveDelayPenalties() Then Exit Sub
                If blnDeptDetail Then If Not SaveDepartmentDetails() Then Exit Sub
                If blnComplianceDetail Then If Not SaveComplianceDetails() Then Exit Sub
                If blnAssoLinks Then If Not SaveAssoLinks() Then Exit Sub
            ElseIf strAssociateTypeID = "02" Then
                If blnVenorDetail Then If Not SaveVendorsMainClientsDetails() Then Exit Sub
                If Not SaveAssoBusinessProjectionInfo(strFinYearID) Then Exit Sub
            End If

            If InStr("__01__02__", "_" & strAssociateTypeID & "_") > 0 Then
                If blnAssoTeamInfo Then If Not SaveAssoTeamInfo() Then Exit Sub
                If blnAssoCommInfo Then If Not SaveAssoCommissionInfo() Then Exit Sub
            End If
            If InStr("__02__21__91__", "_" & strAssociateTypeID & "_") <= 0 Then
                If blnDivisionDetail Then If Not SaveDivisionDetails() Then Exit Sub
            End If

            If strAssociateTypeID = "02" AndAlso blnAssoMachineInfo Then
                If Not SaveAssoMachineInfo() Then Exit Sub
            End If

            ' ------- Save Color Code Information --------------------------------
            If blnStrChangeColorCode Or blnHdrDirty Then
                If Not SaveColorInformation() Then Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' ------- Update Company Details -------------------------------------
            If blnHdrDirty And Val(strAssociateTypeID) = 91 Then
                ' --- Upload Image -------------------------------------------
                CommonFxn.Company.UpdateCompanyDetails()
                If Not UpLoadImage() Then
                    ErrorCode2Msg("Could not upload the Image")
                    Exit Sub
                End If
            End If

            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            RemoveAddressContact()

            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()
            blnRefresh = True
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) & Trim(strRemoveStatus) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode) _
                & IIf(Trim(str0ErrCode) <> "" And Trim(strRemoveStatus) <> "", " PLUS ", "") _
                & IIf(Trim(strRemoveStatus) <> "", "Some of the Address(es) could not be removed", "")
        End Sub

#Region " Associate Header "
        Private Function SaveAssoHeader(ByVal HdrDirty As Boolean) As Boolean
            Dim Qry As String
            If strpRowID = "" Then
                'Generate strpRowID
                strpRowID = CommonFxn.GenerateNewID("AssoHeader")
                'Inserting the Data
                Qry = "Insert into AssoHeader ( pRowID, LocID, AssociateTypeID, AssoType, Name, DisplayName, Abbrv, " & _
                    " IntroBy, GroupID, CategoryID,  CurrencyID, ShipViaID, PriceTermID, PayTermID, ShipmenttermID, WorkFlowID, SRWorkFlowID, " & _
                    " EstYear, TurnoverYear, DollarTurnover, RsTurnover, IntroducedOnDt, Remarks, CIN, RBI, IEC, PAN, TAN, CST, TIN, VendorProCapcity, " & _
                    " ShortageAllowed, ExcessAllowed, PenaltyPage, ShipmentActual, ContainerInfo, ICFormat, ICNumber, ICSign1, ICSign2, ICDateCaption, ICInspDateCaption, " & _
                    " ST, recDirty, recUser, recEnable, DCPage, PMPage,GSTApplicable) " & _
                    " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strAssociateTypeID & "', " & _
                    " " & " '" & strAssociateTypeID & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("Name"), "'", "''") & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("DisplayName"), "'", "''") & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("Abbrv"), "'", "''") & "'," & _
                    " '" & Replace(dtHdr.Rows(0).Item("IntroBy"), "'", "''") & "', " & _
                    " " & IIf(dtHdr.Rows(0).Item("GroupID") = "", "Null", "'" & dtHdr.Rows(0).Item("GroupID") & "'") & ", " & _
                    " " & IIf(dtHdr.Rows(0).Item("CategoryID") = "", "Null", "'" & dtHdr.Rows(0).Item("CategoryID") & "'") & ", " & _
                    " " & IIf(dtHdr.Rows(0).Item("CurrencyID") = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                    " " & IIf(dtHdr.Rows(0).Item("ShipViaID") = "", "Null", "'" & dtHdr.Rows(0).Item("ShipViaID") & "'") & ", " & _
                    " " & IIf(dtHdr.Rows(0).Item("PriceTermID") = "", "Null", "'" & dtHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                    " " & IIf(dtHdr.Rows(0).Item("PayTermID") = "", "Null", "'" & dtHdr.Rows(0).Item("PayTermID") & "'") & ", " & _
                    " " & IIf(dtHdr.Rows(0).Item("ShipmenttermID") = "", "Null", "'" & dtHdr.Rows(0).Item("ShipmenttermID") & "'") & ", " & _
                    " " & IIf(dtHdr.Rows(0).Item("WorkFlowID") = "", "Null", "'" & dtHdr.Rows(0).Item("WorkFlowID") & "'") & ", " & _
                    " " & IIf(dtHdr.Rows(0).Item("SRWorkFlowID") = "", "Null", "'" & dtHdr.Rows(0).Item("SRWorkFlowID") & "'") & ", " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("EstYear")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("TurnoverYear")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("DollarTurnover")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("RsTurnover")), "'", "''") & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("IntroOn"))) & ", " & _
                    " '" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("CIN"), "'", "''") & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("RBI"), "'", "''") & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("IEC"), "'", "''") & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("PAN"), "'", "''") & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("TAN"), "'", "''") & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("CST"), "'", "''") & "', " & _
                    " '" & Replace(dtHdr.Rows(0).Item("TIN"), "'", "''") & "', " & _
                    " " & Val(dtHdr.Rows(0).Item("VendorProCapcity")) & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("ShortageAllowed")) & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("ExcessAllowed")) & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("PenaltyPage")) & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("ShipmentActual")) & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("ContainerInfo")) & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("ICFormat")) & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("ICNumber")) & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ICSign1")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ICSign1")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ICSign2")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ICSign2")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ICDateCaption")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ICDateCaption")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ICInspDateCaption")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ICInspDateCaption")) & "'") & ", " & _
                    " '" & Replace(dtHdr.Rows(0).Item("ST"), "'", "''") & "', " & _
                    " 1, '" & CommonFxn.User.ID & "', " & Val(dtHdr.Rows(0).Item("recEnable")) & "," & _
                    " " & Val(dtHdr.Rows(0).Item("DCPage")) & ", " & Val(dtHdr.Rows(0).Item("PMPage")) & ", " & Val(dtHdr.Rows(0).Item("GSTApplicable")) & _
                    ") "
                If CommonFxn.ExecuteQuery(Qry, strpRowID, "Insertion", "Associate Header") < 0 Then
                    strpRowID = ""
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not insert the header record!")
                    Return False
                End If
            ElseIf HdrDirty Then
                Qry = " Update AssoHeader set Name = '" & Replace(dtHdr.Rows(0).Item("Name"), "'", "''") & "', " & _
                    " DisplayName = '" & Replace(dtHdr.Rows(0).Item("DisplayName"), "'", "''") & "', " & _
                    " Abbrv = '" & Replace(dtHdr.Rows(0).Item("Abbrv"), "'", "''") & "'," & _
                    " Roles = '" & Replace(dtHdr.Rows(0).Item("Roles"), "'", "''") & "', " & _
                    " IntroBy = '" & Replace(dtHdr.Rows(0).Item("IntroBy"), "'", "''") & "', " & _
                    " IntroducedOnDt=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("IntroOn"))) & "," & _
                    " GroupID = " & IIf(dtHdr.Rows(0).Item("GroupID") = "", "Null", "'" & dtHdr.Rows(0).Item("GroupID") & "'") & ", " & _
                    " CategoryID = " & IIf(dtHdr.Rows(0).Item("CategoryID") = "", "Null", "'" & dtHdr.Rows(0).Item("CategoryID") & "'") & ", " & _
                    " CurrencyID = " & IIf(dtHdr.Rows(0).Item("CurrencyID") = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                    " ShipViaID = " & IIf(dtHdr.Rows(0).Item("ShipViaID") = "", "Null", "'" & dtHdr.Rows(0).Item("ShipViaID") & "'") & ", " & _
                    " PriceTermID = " & IIf(dtHdr.Rows(0).Item("PriceTermID") = "", "Null", "'" & dtHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                    " PayTermID = " & IIf(dtHdr.Rows(0).Item("PayTermID") = "", "Null", "'" & dtHdr.Rows(0).Item("PayTermID") & "'") & ", " & _
                    " ShipmenttermID = " & IIf(dtHdr.Rows(0).Item("ShipmenttermID") = "", "Null", "'" & dtHdr.Rows(0).Item("ShipmenttermID") & "'") & ", " & _
                    " WorkFlowID = " & IIf(dtHdr.Rows(0).Item("WorkFlowID") = "", "Null", "'" & dtHdr.Rows(0).Item("WorkFlowID") & "'") & ", " & _
                    " SRWorkFlowID = " & IIf(dtHdr.Rows(0).Item("SRWorkFlowID") = "", "Null", "'" & dtHdr.Rows(0).Item("SRWorkFlowID") & "'") & ", " & _
                    " EstYear = '" & Replace(Trim(dtHdr.Rows(0).Item("EstYear")), "'", "''") & "', " & _
                    " TurnoverYear = '" & Replace(Trim(dtHdr.Rows(0).Item("TurnoverYear")), "'", "''") & "', " & _
                    " DollarTurnover = '" & Replace(Trim(dtHdr.Rows(0).Item("DollarTurnover")), "'", "''") & "', " & _
                    " RsTurnover = '" & Replace(Trim(dtHdr.Rows(0).Item("RsTurnover")), "'", "''") & "', " & _
                    " Remarks = '" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                    " CIN = '" & Replace(dtHdr.Rows(0).Item("CIN"), "'", "''") & "', " & _
                    " RBI = '" & Replace(dtHdr.Rows(0).Item("RBI"), "'", "''") & "', " & _
                    " IEC = '" & Replace(dtHdr.Rows(0).Item("IEC"), "'", "''") & "', " & _
                    " PAN = '" & Replace(dtHdr.Rows(0).Item("PAN"), "'", "''") & "', " & _
                    " TAN = '" & Replace(dtHdr.Rows(0).Item("TAN"), "'", "''") & "', " & _
                    " CST = '" & Replace(dtHdr.Rows(0).Item("CST"), "'", "''") & "', " & _
                    " ST = '" & Replace(dtHdr.Rows(0).Item("ST"), "'", "''") & "', " & _
                    " TIN = '" & Replace(dtHdr.Rows(0).Item("TIN"), "'", "''") & "', " & _
                    " VendorProCapcity =" & Val(dtHdr.Rows(0).Item("VendorProCapcity")) & ", " & _
                    " ShortageAllowed = " & Val(dtHdr.Rows(0).Item("ShortageAllowed")) & ", " & _
                    " ExcessAllowed = " & Val(dtHdr.Rows(0).Item("ExcessAllowed")) & ", " & _
                    " PenaltyPage = " & Val(dtHdr.Rows(0).Item("PenaltyPage")) & ", " & _
                    " ShipmentActual = " & Val(dtHdr.Rows(0).Item("ShipmentActual")) & ", " & _
                    " ContainerInfo = " & Val(dtHdr.Rows(0).Item("ContainerInfo")) & ", " & _
                    " ICFormat = " & Val(dtHdr.Rows(0).Item("ICFormat")) & ", " & _
                    " ICNumber = " & Val(dtHdr.Rows(0).Item("ICNumber")) & ", " & _
                    " ICSign1 = " & IIf(Trim(dtHdr.Rows(0).Item("ICSign1")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ICSign1")) & "'") & ", " & _
                    " ICSign2 = " & IIf(Trim(dtHdr.Rows(0).Item("ICSign2")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ICSign2")) & "'") & ", " & _
                    " ICDateCaption = " & IIf(Trim(dtHdr.Rows(0).Item("ICDateCaption")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ICDateCaption")) & "'") & ", " & _
                    " ICInspDateCaption = " & IIf(Trim(dtHdr.Rows(0).Item("ICInspDateCaption")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("ICInspDateCaption")) & "'") & ", " & _
                    " DCPage = " & Val(dtHdr.Rows(0).Item("DCPage")) & ", " & _
                    " PMPage = " & Val(dtHdr.Rows(0).Item("PMPage")) & ", " & _
                    " GSTApplicable = " & Val(dtHdr.Rows(0).Item("GSTApplicable")) & ", "
                If dtHdr.Rows(0).Item("chkApprove") <> IIf(IsDBNull(dtHdr.Rows(0).Item("ApproveDt")), 0, 1) Then
                    Qry &= " ApproveDt = " & IIf(dtHdr.Rows(0).Item("chkApprove") = 0, "Null", "getdate()") & ", "
                End If
                Qry &= " recEnable = " & Val(dtHdr.Rows(0).Item("recEnable")) & ", " & _
                    " recDirty = 1, recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
                    " Where prowID = '" & strpRowID & "' "
                If CommonFxn.ExecuteQuery(Qry, strpRowID, "Updation of Header ", "Customer Profile") < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update the header record!")
                    Return False
                End If
            End If

            '-------------------Save Address - Default Ship To ---------------------------------------------------------
            For i = 0 To dtAdd.Rows.Count - 1
                If dtAdd.Rows(i).Item("recDirty") = 1 Then
                    Qry = "Update AssoAddress set DefaultShipTo=" & dtAdd.Rows(i).Item("DefaultShipTo") & " " & _
                        " Where pRowID = '" & dtAdd.Rows(i).Item("pRowID") & "' "
                    If CommonFxn.ExecuteQuery(Qry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Set Default Ship To status!")
                        Return False
                    End If
                End If
            Next
            '-----------------------------------------------------------------------------------------------------------

            '-------------------Save Contact Information----------------------------------------------------------------
            For i = 0 To dtCont.Rows.Count - 1
                If dtCont.Rows(i).Item("recDirty") = 1 Then
                    Qry = "Update AssoContact set recEnable=" & dtCont.Rows(i).Item("recEnable") & " " & _
                        " Where pRowID = '" & dtCont.Rows(i).Item("pRowID") & "' "
                    If CommonFxn.ExecuteQuery(Qry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Set Contact As Enabled Or Disabled!")
                        Return False
                    End If
                    If dtCont.Rows(i).Item("recEnable") = 0 And Trim(dtCont.Rows(i).Item("LoginID")) <> "" Then
                        If Not CommonFxn.User.DeactivateUser(Trim(dtCont.Rows(i).Item("LoginID"))) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not deactivate user record!")
                            Return False
                        End If
                    End If
                End If
            Next
            '-----------------------------------------------------------------------------------------------------------
            Return True
        End Function
        Private Function GetAssoHeader() As Boolean
            Dim i As Integer
            Dim blnDirty, blnProjDirty As Boolean
            Dim drTemp(), drCont() As DataRow
            Dim arrTemp(), arrContRem() As String

            blnDirty = False : blnProjDirty = False
            ' -- Get Header Information ----------------------------------
            blnDirty = GetOneValuesToOneField("recEnable", Val(Request("chkEnable")), blnDirty)
            blnDirty = GetOneValuesToOneField("chkApprove", Val(Request("hdApprove")), blnDirty)
            blnDirty = GetOneValuesToOneField("Name", Trim(Request("txtName")), blnDirty)
            blnDirty = GetOneValuesToOneField("DisplayName", Trim(Request("txtDispName")), blnDirty)
            blnDirty = GetOneValuesToOneField("Abbrv", Trim(Request("txtAbb")), blnDirty)
            blnDirty = GetOneValuesToOneField("IntroBy", Trim(Request("txtIntroBy")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IntroOn", Trim(Request("txtIntroOn")), blnDirty, "D")
            blnDirty = GetOneValuesToOneField("CategoryID", cboCategory.SelectedValue, blnDirty)
            blnStrChangeColorCode = GetOneValuesToOneField("ColorID", CboColorCode.SelectedValue, blnStrChangeColorCode)
            blnDirty = GetOneValuesToOneField("GroupName", Trim(Request("hdGroup")), blnDirty)
            blnDirty = GetOneValuesToOneField("GroupID", Trim(Request("hdGroupID")), blnDirty)
            blnDirty = GetOneValuesToOneField("Remarks", Trim(Request("txtRemarks")), blnDirty)
            blnDirty = GetOneValuesToOneField("VendorProCapcity", Trim(Request("txtvendorprod")), blnDirty) '' Added By Niraj 25-Aprl-2015


            If strAssociateTypeID = "01" Then
                blnDirty = GetOneValuesToOneField("CurrencyID", cboCurrency.SelectedValue, blnDirty)
                blnDirty = GetOneValuesToOneField("ShipViaID", cboShipVia.SelectedValue, blnDirty)
                blnDirty = GetOneValuesToOneField("PriceTermID", cboPriceTerm.SelectedValue, blnDirty)
                blnDirty = GetOneValuesToOneField("PayTermID", cboPayTerm.SelectedValue, blnDirty)
                blnDirty = GetOneValuesToOneField("ShipmenttermID", cboShipmentTerm.SelectedValue, blnDirty)
                blnDirty = GetOneValuesToOneField("Remarks", Trim(Request("txtRemarks")), blnDirty) '---- Pooja [22-Oct-2007]  Checking for Remarks field ---------------------
                blnDirty = GetOneValuesToOneField("ShortageAllowed", Val(Request("txtShortageAllowed")), blnDirty)
                blnDirty = GetOneValuesToOneField("ExcessAllowed", Val(Request("txtExcessAllowed")), blnDirty)
                blnDirty = GetOneValuesToOneField("PenaltyPage", Val(Request("txtPenaltyPage")), blnDirty)
                blnDirty = GetOneValuesToOneField("ShipmentActual", cboShipmentActual.SelectedValue, blnDirty)
                blnDirty = GetOneValuesToOneField("ContainerInfo", cboContainerInfo.SelectedValue, blnDirty)
                blnDirty = GetOneValuesToOneField("ICFormat", cboICFormat.SelectedValue, blnDirty)
                blnDirty = GetOneValuesToOneField("ICNumber", IIf(cboICFormat.SelectedValue > 0, cboICNumber.SelectedValue, 0), blnDirty)
                blnDirty = GetOneValuesToOneField("ICSign1", IIf(cboICFormat.SelectedValue > 0, Trim(cboICSign1.SelectedValue), ""), blnDirty)
                blnDirty = GetOneValuesToOneField("ICSign2", IIf(cboICFormat.SelectedValue = 1, Trim(cboICSign2.SelectedValue), ""), blnDirty)

                blnDirty = GetOneValuesToOneField("ICDateCaption", Trim(Request("txtICDateCaption")), blnDirty)
                blnDirty = GetOneValuesToOneField("ICInspDateCaption", Trim(Request("txtICInspDateCaption")), blnDirty)

                blnDirty = GetOneValuesToOneField("WorkFlowDs", Trim(Request("hdWorkFlowDs")), blnDirty)
                blnDirty = GetOneValuesToOneField("WorkFlowID", Trim(Request("hdWorkFlowID")), blnDirty)
                blnDirty = GetOneValuesToOneField("SRWorkFlowDs", Trim(Request("hdSRWorkFlowDs")), blnDirty)
                blnDirty = GetOneValuesToOneField("SRWorkFlowID", Trim(Request("hdSRWorkFlowID")), blnDirty)

                If CommonFxn.GetValidationValue("111") > 0 Then
                    blnDirty = GetOneValuesToOneField("DCPage", Val(Request("txtDCPage")), blnDirty)
                    blnDirty = GetOneValuesToOneField("PMPage", Val(Request("txtPMPage")), blnDirty)
                End If
                blnDirty = GetOneValuesToOneField("GSTApplicable", Val(Request("chkGSTApplicable")), blnDirty)
                blnProjDirty = GetOneValuesToOneField("BusinessProjection", Val(Request("txtFiscalYearValue")), blnProjDirty)
                If blnProjDirty Then dtHdr.Rows(0).Item("BussProjDirty") = 1

            ElseIf strAssociateTypeID = "02" Then
                blnDirty = GetOneValuesToOneField("EstYear", Trim(Request("txtYearEst")), blnDirty)
                blnDirty = GetOneValuesToOneField("TurnoverYear", Trim(Request("txtYear")), blnDirty)
                blnDirty = GetOneValuesToOneField("DollarTurnover", Trim(Request("txtTurnoverDollars")), blnDirty)
                blnDirty = GetOneValuesToOneField("RsTurnover", Trim(Request("txtTurnoverRs")), blnDirty)
                blnDirty = GetOneValuesToOneField("ST", Trim(Request("txtST")), blnDirty)
                blnProjDirty = GetOneValuesToOneField("BusinessProjection", Val(Request("txtFiscalYearValue")), blnProjDirty)
                If blnProjDirty Then dtHdr.Rows(0).Item("BussProjDirty") = 1

            ElseIf strAssociateTypeID = "21" Then
                blnDirty = GetOneValuesToOneField("Roles", GetLiasionAgencyRoles(), blnDirty)

            ElseIf strAssociateTypeID = "91" Then
                blnDirty = GetOneValuesToOneField("CIN", Trim(Request("txtCIN")), blnDirty)
                blnDirty = GetOneValuesToOneField("RBI", Trim(Request("txtRBI")), blnDirty)
                blnDirty = GetOneValuesToOneField("IEC", Trim(Request("txtIEC")), blnDirty)
                blnDirty = GetOneValuesToOneField("PAN", Trim(Request("txtPAN")), blnDirty)
                blnDirty = GetOneValuesToOneField("TAN", Trim(Request("txtTAN")), blnDirty)
                blnDirty = GetOneValuesToOneField("CST", Trim(Request("txtCST")), blnDirty)
                blnDirty = GetOneValuesToOneField("ST", Trim(Request("txtST")), blnDirty)
            End If
            blnDirty = GetOneValuesToOneField("TIN", Trim(Request("txtTIN")), blnDirty)
            ' --------------------------------------------------------------------

            ' -- Remove Addresses ------------------------------------------------
            arrTemp = Request.Form.GetValues("chkRemAdd")
            If Not IsNothing(arrTemp) Then
                For i = 0 To UBound(arrTemp)
                    drTemp = dtAdd.Select("pRowID= '" & arrTemp(i) & "'")
                    If drTemp.Length > 0 Then
                        drTemp(0).Item("RemoveFlag") = 1
                    End If
                Next
            End If
            ' --------------------------------------------------------------------

            '--- Update Default Ship to Address ----------------------------------
            Dim strContact As String
            Dim intEnable As Int16
            strContact = Trim(Request("chkDefaultShipTo"))
            For i = 0 To dtAdd.Rows.Count - 1
                If Trim(Request("HdSaveShipTo")) = "" Then
                    intEnable = IIf(InStr(strContact, dtAdd.Rows(i).Item("pRowID")) > 0, 1, 0)
                    If dtAdd.Rows(i).Item("DefaultShipTo") <> intEnable Then
                        dtAdd.Rows(i).Item("DefaultShipTo") = intEnable
                        dtAdd.Rows(i).Item("recDirty") = 1
                    End If
                Else
                    arrTemp = Trim(Request("HdSaveShipTo")).Split("|")
                    If dtAdd.Rows(i).Item("pRowID") = arrTemp(0) Then
                        dtAdd.Rows(i).Item("DefaultShipTo") = Val(arrTemp(1))
                        dtAdd.Rows(i).Item("recDirty") = 1
                    End If
                End If
            Next
            'strContact = Trim(Request("chkDefaultShipTo"))
            'For i = 0 To dtAdd.Rows.Count - 1
            '    If Trim(Request("HdSaveShipTo")) = "" Then
            '        intEnable = IIf(InStr(strContact, dtAdd.Rows(i).Item("pRowID")) > 0, 1, 0)
            '    Else
            '        intEnable = IIf(Trim(Request("HdSaveShipTo")) = "", 0, 1)
            '    End If
            '    ' intEnable = IIf(InStr(strContact, dtAdd.Rows(i).Item("pRowID")) > 0, 1, 0)
            '    If dtAdd.Rows(i).Item("DefaultShipTo") <> intEnable Then
            '        dtAdd.Rows(i).Item("DefaultShipTo") = intEnable
            '        dtAdd.Rows(i).Item("recDirty") = 1
            '    End If
            'Next
            ' --------------------------------------------------------------------

            '---Remove Contact-----------------------------------------------------
            arrContRem = Request.Form.GetValues("chkRemCont")
            If Not IsNothing(arrContRem) Then
                For i = 0 To UBound(arrContRem)
                    drCont = dtCont.Select("pRowID= '" & arrContRem(i) & "'")
                    If drCont.Length > 0 Then
                        drCont(0).Item("RemoveFlag") = 1
                    End If
                Next
            End If
            ' --------------------------------------------------------------------

            '---Set Contact Status ------------------------------------------------
            strContact = Trim(Request("chkContrecEnable"))
            For i = 0 To dtCont.Rows.Count - 1
                If Trim(Request("HdSaveActive")) = "" Then
                    intEnable = IIf(InStr(strContact, dtCont.Rows(i).Item("pRowID")) > 0, 1, 0)
                    If dtCont.Rows(i).Item("recEnable") <> intEnable Then
                        dtCont.Rows(i).Item("recEnable") = intEnable
                        dtCont.Rows(i).Item("recDirty") = 1
                    End If
                Else
                    arrTemp = Trim(Request("HdSaveActive")).Split("|")
                    If dtCont.Rows(i).Item("pRowID") = arrTemp(0) Then
                        dtCont.Rows(i).Item("recEnable") = Val(arrTemp(1))
                        dtCont.Rows(i).Item("recDirty") = 1
                    End If
                End If
            Next

            Return blnDirty
        End Function
        Private Function GetLiasionAgencyRoles() As String
            Dim intRoleLoop, intIsRoleChecked As Integer
            Dim strRoleString As String

            strRoleString = ""
            For intRoleLoop = 1 To 20
                intIsRoleChecked = Val(Request("chkAllianceRole" & Format(intRoleLoop, "00")))
                strRoleString &= Format(intIsRoleChecked, "0")
            Next
            Return strRoleString
        End Function
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, Optional ByVal blnDirty As Boolean = False, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtHdr.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtHdr.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If dtHdr.Rows(0).Item(strFieldName) <> strObjectValue Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
#End Region

#Region " Associate Address & Contacts "
        Private Sub RemoveAddressContact()
            Dim intLoop, intDeleteStatus As Int16
            Dim Qry As String
            ' -- Save Associate Address (Remove only)---------------
            For intLoop = 0 To dtAdd.Rows.Count - 1
                If dtAdd.Rows(intLoop).Item("RemoveFlag") = 1 Then
                    If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                        ErrorCode2Msg("DB connectivity failed!")
                        Exit Sub
                    End If
                    intDeleteStatus = IIf(CommonFxn.CheckForeignKey("AssoAddress", strAssociateTypeID, dtAdd.Rows(intLoop).Item("pRowID")), -1, 0)

                    ' Remove Address
                    If intDeleteStatus >= 0 Then
                        Qry = " Delete from AssoAddress where pRowID = '" & dtAdd.Rows(intLoop).Item("pRowID") & "'"
                        intDeleteStatus = CommonFxn.ExecuteQuery(Qry, dtAdd.Rows(intLoop).Item("pRowID"), "Deletion", "AssoAddress")
                    End If
                    If intDeleteStatus < 0 Then
                        strRemoveStatus &= "0`" & dtAdd.Rows(intLoop).Item("DisplayName") & "|"
                        CommonFxn.ExecuteQuery("RollBack Tran")
                    Else
                        CommonFxn.ExecuteQuery("Commit Tran")
                    End If
                End If
            Next
            '-------------------------------------------------------

            ' -- Save Contact (Remove only) -----------------------------
            For intLoop = 0 To dtCont.Rows.Count - 1
                If dtCont.Rows(intLoop).Item("RemoveFlag") = 1 Then
                    If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                        ErrorCode2Msg("DB connectivity failed!")
                        Exit Sub
                    End If
                    intDeleteStatus = IIf(CommonFxn.CheckForeignKey("AssoContact", strAssociateTypeID, dtCont.Rows(intLoop).Item("pRowID")), -1, 0)

                    ' Remove Conatct
                    If intDeleteStatus >= 0 Then
                        Qry = " Delete from AssoContact where pRowID = '" & dtCont.Rows(intLoop).Item("pRowID") & "'"
                        intDeleteStatus = CommonFxn.ExecuteQuery(Qry, dtCont.Rows(intLoop).Item("pRowID"), "Deletion", "AssoContact")
                    End If
                    If intDeleteStatus < 0 Then
                        strRemoveStatus &= "0`" & dtCont.Rows(intLoop).Item("DisplayName") & "|"
                        CommonFxn.ExecuteQuery("RollBack Tran")
                    Else
                        CommonFxn.ExecuteQuery("Commit Tran")
                    End If
                End If
            Next
            '-------------------------------------------
        End Sub
#End Region

#Region " Division Details "
        Private Function SaveDivisionDetails() As Boolean
            Dim i As Integer
            Dim Qry As String

            For i = 0 To dtDivision.Rows.Count - 1
                If dtDivision.Rows(i).Item("IsDirty") = 1 Then
                    If dtDivision.Rows(i).Item("IsSelected") = 1 Then        ' Insert
                        Qry = "Insert into AssoDivision ( AssoID, TeamID, " & _
                            " recDirty, recEnable, recUser) " & _
                            " Values ('" & strpRowID & "', '" & Trim(dtDivision.Rows(i).Item("TeamID")) & "', " & _
                            " 1, 1, '" & CommonFxn.User.ID & "')"
                    Else                                                    ' Delete
                        Qry = " Delete AssoDivision " & _
                            " Where TeamID = '" & Trim(dtDivision.Rows(i).Item("TeamID")) & "' " & _
                            "   And AssoID = '" & strpRowID & "' "
                    End If
                    If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                End If
            Next
            Return True
        End Function
        Private Function GetDivisionDetails() As Boolean
            Dim drTeamDtl() As DataRow
            Dim arr(), arrRow() As String
            Dim intCounter As Integer

            If Trim(Request("hdDivision_Save")) = "" Then Return False

            arrRow = Split(Trim(Request("hdDivision_Save")), "~")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "|")
                If arr.Length > 1 Then
                    drTeamDtl = dtDivision.Select("TeamID='" & Trim(arr(0)) & "'")

                    If drTeamDtl.Length > 0 Then
                        If drTeamDtl(0).Item("IsSelected") <> Val(arr(1)) Then
                            drTeamDtl(0).Item("IsSelected") = Val(arr(1))
                            drTeamDtl(0).Item("IsDirty") = 1
                            GetDivisionDetails = True
                        End If
                    End If
                End If
            Next
        End Function
#End Region

#Region " Product Details "
        Private Function SaveProductDetails() As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String

            For i = 0 To dtProduct.Rows.Count - 1
                If Trim(dtProduct.Rows(i).Item("pRowID")) = "" Then
                    If dtProduct.Rows(i).Item("IsSelected") = 1 Then   ' Insert
                        strNewID = CommonFxn.GenerateNewID("AssoProduct")
                        Qry = "Insert into AssoProduct " & _
                            " (pRowID, LocID, AssoID, AssoMainID, ProductID, SubCategoryID, CategoryID, " & _
                            " recDirty, recEnable, recUser) " & _
                            " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strpRowID & "', " & _
                            " '" & strAssociateTypeID & "', " & _
                            " " & IIf(Trim(dtProduct.Rows(i).Item("ProductID")) = "", "null", "'" & Trim(dtProduct.Rows(i).Item("ProductID")) & "'") & ", " & _
                            " " & IIf(Trim(dtProduct.Rows(i).Item("SubCategoryID")) = "", "null", "'" & Trim(dtProduct.Rows(i).Item("SubCategoryID")) & "'") & ", " & _
                            " " & IIf(Trim(dtProduct.Rows(i).Item("CategoryID")) = "", "null", "'" & Trim(dtProduct.Rows(i).Item("CategoryID")) & "'") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry, strNewID, "Insertion", "Associate Product") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not insert the Product Record!")
                            Return False
                        End If
                    End If
                Else
                    If dtProduct.Rows(i).Item("IsSelected") = 1 Then   ' Update
                        Qry = "Update AssoProduct Set " & _
                            " ProductID = " & IIf(Trim(dtProduct.Rows(i).Item("ProductID")) = "", "null", "'" & Trim(dtProduct.Rows(i).Item("ProductID")) & "'") & ", " & _
                            " SubCategoryID = " & IIf(Trim(dtProduct.Rows(i).Item("SubCategoryID")) = "", "null", "'" & Trim(dtProduct.Rows(i).Item("SubCategoryID")) & "'") & ", " & _
                            " CategoryID = " & IIf(Trim(dtProduct.Rows(i).Item("CategoryID")) = "", "null", "'" & Trim(dtProduct.Rows(i).Item("CategoryID")) & "'") & ", " & _
                            " recEnable = 1, recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & dtProduct.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtProduct.Rows(i).Item("pRowID"), "Updation of Product", "Associate") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update the Product record!")
                            Return False
                        End If
                    Else                                                    ' Delete
                        '- delete from TeamAssociate-----------------------------
                        Qry = " Delete from TeamAssociate where AssProdRowID = '" & dtProduct.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtProduct.Rows(i).Item("pRowID"), "Deletion", "TeamAssociate") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete the Teams associated with the Product!")
                            Return False
                        End If
                        '--------------------------------------------------------

                        Qry = "Delete AssoProduct  " & _
                            " Where pRowID='" & dtProduct.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtProduct.Rows(i).Item("pRowID"), "Deletion of Product", "Associate") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete the Product record!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetProductDetails() As Boolean
            Dim drPrdDetail(), drPrdNew As DataRow
            Dim arr(), arrRow() As String
            Dim intCounter As Integer

            If Trim(Request("hdProduct_Save")) = "" Then Return False

            arrRow = Split(Trim(Request("hdProduct_Save")), "~")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "|")
                If arr.Length < 8 Then ReDim Preserve arrRow(7)
                drPrdDetail = dtProduct.Select("pRowID='" & Trim(arr(0)) & "'")

                If drPrdDetail.Length = 0 Then
                    drPrdNew = dtProduct.NewRow()
                    drPrdNew.Item("pRowID") = ""
                    drPrdNew.Item("ProductID") = Trim(arr(1))
                    drPrdNew.Item("ProductDescr") = Trim(arr(2))
                    drPrdNew.Item("SubCategoryID") = Trim(arr(3))
                    drPrdNew.Item("SubCategoryDescr") = Trim(arr(4))
                    drPrdNew.Item("CategoryID") = Trim(arr(5))
                    drPrdNew.Item("CategoryDescr") = Trim(arr(6))
                    drPrdNew.Item("IsSelected") = Val(arr(7))
                    dtProduct.Rows.Add(drPrdNew)
                    GetProductDetails = True
                Else
                    If drPrdDetail(0).Item("ProductID") <> Trim(arr(1)) _
                            Or drPrdDetail(0).Item("ProductDescr") <> Trim(arr(2)) _
                            Or drPrdDetail(0).Item("SubCategoryID") <> Trim(arr(3)) _
                            Or drPrdDetail(0).Item("SubCategoryDescr") <> Trim(arr(4)) _
                            Or drPrdDetail(0).Item("CategoryID") <> Trim(arr(5)) _
                            Or drPrdDetail(0).Item("CategoryDescr") <> Trim(arr(6)) _
                            Or drPrdDetail(0).Item("IsSelected") <> Val(arr(7)) Then
                        drPrdDetail(0).Item("ProductID") = Trim(arr(1))
                        drPrdDetail(0).Item("ProductDescr") = Trim(arr(2))
                        drPrdDetail(0).Item("SubCategoryID") = Trim(arr(3))
                        drPrdDetail(0).Item("SubCategoryDescr") = Trim(arr(4))
                        drPrdDetail(0).Item("CategoryID") = Trim(arr(5))
                        drPrdDetail(0).Item("CategoryDescr") = Trim(arr(6))
                        drPrdDetail(0).Item("IsSelected") = Val(arr(7))
                        GetProductDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Nominated Alliance Details "
        Private Function SaveNominatedAllianceDetails() As Boolean
            Dim i As Integer
            Dim Qry As String

            For i = 0 To dtNominatedAlliances.Rows.Count - 1
                Qry = " Select AllianceID From AssoAlliances " & _
                    " Where AssoID = '" & strpRowID & "' And AllianceID = '" & Trim(dtNominatedAlliances.Rows(i).Item("AllianceID")) & "' "
                dsAssoInfo = CommonFxn.GetData(Qry)

                If dsAssoInfo.Tables(0).Rows.Count < 1 Then
                    If Val(dtNominatedAlliances.Rows(i).Item("IsSelected")) = 1 Then    ' Insert
                        Qry = "Insert into AssoAlliances (AllianceID, AssoID, recDirty, recEnable, recUser) " & _
                            " Values ('" & Trim(dtNominatedAlliances.Rows(i).Item("AllianceID")) & "', " & _
                            " '" & strpRowID & "', 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not insert the Nominated Alliances " & Trim(dtNominatedAlliances.Rows(i).Item("AllianceName")) & "!")
                            Return False
                        End If
                    End If
                Else
                    If Val(dtNominatedAlliances.Rows(i).Item("IsSelected")) = 0 Then    ' Delete
                        Qry = "Delete AssoAlliances " & _
                            " Where AssoID = '" & strpRowID & "' And AllianceID = '" & Trim(dtNominatedAlliances.Rows(i).Item("AllianceID")) & "' "
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete the Nominated Alliances " & Trim(dtNominatedAlliances.Rows(i).Item("AllianceName")) & "!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetNominatedAllianceDetails() As Boolean
            Dim drNADetail(), drNANew As DataRow
            Dim arrNA(), arrRowNA() As String
            Dim intCount As Integer

            If Trim(Request("hdNominatedAlliances_Save")) = "" Then Return False

            arrRowNA = Split(Request("hdNominatedAlliances_Save"), "~")
            If IsNothing(arrRowNA) Then Return False

            For intCount = 0 To arrRowNA.Length - 1
                arrNA = Split(arrRowNA(intCount), "|")
                If arrNA.Length < 4 Then ReDim Preserve arrRowNA(3)
                drNADetail = dtNominatedAlliances.Select("AllianceID='" & Trim(arrNA(0)) & "'")

                If drNADetail.Length < 1 Then
                    drNANew = dtNominatedAlliances.NewRow()
                    drNANew.Item("AllianceID") = Trim(arrNA(0))
                    drNANew.Item("AllianceName") = Trim(arrNA(1))
                    drNANew.Item("Roles") = Trim(arrNA(2))
                    drNANew.Item("IsSelected") = Val(arrNA(3))
                    dtNominatedAlliances.Rows.Add(drNANew)
                    GetNominatedAllianceDetails = True
                Else
                    If drNADetail(0).Item("IsSelected") <> Val(arrNA(3)) Then
                        drNADetail(0).Item("IsSelected") = Val(arrNA(3))
                        GetNominatedAllianceDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Delay Penalties "
        Private Function SaveDelayPenalties() As Boolean
            Dim i As Integer
            Dim strQry, strNewRowID, strDefaultRateID As String

            strNewRowID = "" : strDefaultRateID = ""
            For i = 0 To dtPenalties.Rows.Count - 1
                If Trim(dtPenalties.Rows(i).Item("pRowID")) = "" Then
                    If Val(dtPenalties.Rows(i).Item("IsSelected")) = 1 Then       ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("AssoDelayPenalties")
                        strQry = "Insert into AssoDelayPenalties ( pRowID, LocID, AssoID, " & _
                            " PenaltySymbol, PenaltySlab, PenaltyPage," & _
                            " recEnable, recDirty, recAddUser, recUser) " & _
                            " Values ('" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            "  '" & strpRowID & "', " & _
                            " '" & Trim(dtPenalties.Rows(i).Item("PenaltySymbol")) & "', " & _
                            " " & Val(dtPenalties.Rows(i).Item("PenaltySlab")) & ", " & _
                            " " & Val(dtPenalties.Rows(i).Item("PenaltyPage")) & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not insert Delay Penalty Details!")
                            Return False
                        End If
                        dtPenalties.Rows(i).Item("pRowID") = strNewRowID
                    End If
                Else
                    strNewRowID = dtPenalties.Rows(i).Item("pRowID")
                    If Val(dtPenalties.Rows(i).Item("IsSelected")) = 1 Then       ' Update
                        strQry = "Update AssoDelayPenalties Set " & _
                            " PenaltySymbol = '" & Trim(dtPenalties.Rows(i).Item("PenaltySymbol")) & "', " & _
                            " PenaltySlab = " & Val(dtPenalties.Rows(i).Item("PenaltySlab")) & ", " & _
                            " PenaltyPage = " & Val(dtPenalties.Rows(i).Item("PenaltyPage")) & ", " & _
                            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtPenalties.Rows(i).Item("pRowID") & "' " & _
                            "       And AssoID = '" & strpRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update Delay Penalty Details!")
                            Return False
                        End If
                    Else                                                    ' Delete
                        strQry = "Delete AssoDelayPenalties " & _
                            " Where pRowID = '" & dtPenalties.Rows(i).Item("pRowID") & "' " & _
                            "       And AssoID = '" & strpRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete Delay Penalty Details!")
                            Return False
                        End If
                    End If
                End If
            Next

            Return True
        End Function
        Private Function GetDelayPenalties() As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer
            If Trim(Request("hdAssoPenalties_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdAssoPenalties_Save")), "|")
            If IsNothing(arrRowVal) Then Return False

            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "~")
                If arrVal.Length < 4 Then ReDim Preserve arrRowVal(5)
                drDtl = dtPenalties.Select("pRowID='" & Trim(arrVal(0)) & "' ")

                If drDtl.Length = 0 Then
                    drNewRow = dtPenalties.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("PenaltySymbol") = Trim(arrVal(1))
                    drNewRow.Item("PenaltySlab") = Val(arrVal(2))
                    drNewRow.Item("PenaltyPage") = Val(arrVal(3))
                    drNewRow.Item("IsSelected") = Val(arrVal(4))
                    dtPenalties.Rows.Add(drNewRow)
                    GetDelayPenalties = True
                Else
                    If drDtl(0).Item("PenaltySymbol") <> Trim(arrVal(1)) _
                            Or drDtl(0).Item("PenaltySlab") <> Val(arrVal(2)) _
                            Or drDtl(0).Item("PenaltyPage") <> Val(arrVal(3)) _
                            Or drDtl(0).Item("IsSelected") <> Val(arrVal(4)) Then
                        drDtl(0).Item("PenaltySymbol") = Trim(arrVal(1))
                        drDtl(0).Item("PenaltySlab") = Val(arrVal(2))
                        drDtl(0).Item("PenaltyPage") = Val(arrVal(3))
                        drDtl(0).Item("IsSelected") = Val(arrVal(4))
                        GetDelayPenalties = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Department Details "
        Private Function SaveDepartmentDetails() As Boolean
            Dim i As Integer
            Dim Qry, strNewID, sOverHeadstring, sCommissionSetting As String

            For i = 0 To dtDept.Rows.Count - 1

                sOverHeadstring = Trim(dtDept.Rows(i).Item("OverHeads"))
                sCommissionSetting = Trim(dtDept.Rows(i).Item("CommissionSetting"))

                If Trim(dtDept.Rows(i).Item("pRowID")) = "" And Trim(dtDept.Rows(i).Item("DeptID")) <> "000" Then
                    If dtDept.Rows(i).Item("IsSelected") = 1 Then   ' Insert
                        strNewID = CommonFxn.GenerateNewID("AssoDepartment")
                        Qry = "Insert into AssoDepartment " & _
                            " (pRowID, LocID, AssoID, AssoMainID, DeptID,Freights, recDirty, recEnable, recUser) " & _
                            " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strpRowID & "', " & _
                            " '" & strAssociateTypeID & "', " & _
                            " '" & Trim(dtDept.Rows(i).Item("DeptID")) & "', " & _
                            " '" & Val(dtDept.Rows(i).Item("Freights")) & "', " & _
                            " 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry, strNewID, "Insertion", "Associate Department") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not insert the Department Record!")
                            Return False
                        End If

                        'OverHead Insert Start-----------------------------------------------------------------------------------16 Dec 14 By DK
                        If Not SaveDepartmentwiseOverhead(0, strNewID, sOverHeadstring, strpRowID) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Insert Export & Vendor Overheads!")
                            Return False
                        End If
                        'OverHead Insert End-----------------------------------------------------------------------------------16 Dec 14 By DK

                        'OverHead Insert Start-----------------------------------------------------------------------------------16 Dec 14 By DK
                        If Not SaveDepartmentwiseCommissionSetting(0, strNewID, sCommissionSetting, strpRowID) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Insert Department wise Commission Setting")
                            Return False
                        End If
                        'OverHead Insert End-----------------------------------------------------------------------------------16 Dec 14 By DK

                    End If
                Else
                    If dtDept.Rows(i).Item("IsSelected") = 1 Then   ' Update
                        'Execute This Method Because Update Freights Column in Table(AC Brother Cutomization)-------------------------16 Dec 14 By DK
                        Qry = "Update AssoDepartment Set " & _
                            " Freights = '" & Val(dtDept.Rows(i).Item("Freights")) & "', " & _
                            " recEnable = 1, recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & dtDept.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtDept.Rows(i).Item("pRowID"), "Updation of Department", "Associate") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update the Department record!")
                            Return False
                        End If

                        If Not SaveDepartmentwiseOverhead(0, Trim(dtDept.Rows(i).Item("pRowID")), sOverHeadstring, strpRowID) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update Export & Vendor Overheads!")
                            Return False
                        End If
                        'Execute This Method Because Update Freights Column in Table(AC Brother Cutomization)-------------------------16 Dec 14 By DK

                        If Not SaveDepartmentwiseCommissionSetting(0, Trim(dtDept.Rows(i).Item("pRowID")), sCommissionSetting, strpRowID) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update Department wise Commission Setting!")
                            Return False
                        End If


                        ' Update Team Info
                        If Not SaveAssoTeamInfo(dtDept.Rows(i)) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update the Teams associated with the Department!")
                            Return False
                        End If

                        ' Update Commission Info
                        If Not SaveAssoCommissionInfo(dtDept.Rows(i)) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update the Commission for the Department!")
                            Return False
                        End If

                        ' Update from Business Projection Records
                        If Not SaveAssoBusinessProjectionInfo(strFinYearID, dtDept.Rows(i)) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update the Business Projection for the Department!")
                            Return False
                        End If

                        ' In case of Virtual Department
                        If dtDept.Rows(i).Item("DeptID") = "000" Then
                            Qry = "Update AssoHeader Set VirtualDeptID = '000' " & _
                              " Where pRowID='" & strpRowID & "'"
                            If CommonFxn.ExecuteQuery(Qry, dtDept.Rows(i).Item("pRowID"), "Insertion of Virtual Department", "Associate") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Delete the Virtual Department record!")
                                Return False
                            End If
                        End If

                    Else                                            ' Delete
                        ' Delete from Team Associated
                        If Not DeleteAssoTeamInfo(dtDept.Rows(i).Item("pRowID")) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete the Teams associated with the Department!")
                            Return False
                        End If

                        ' Delete from Commission Records
                        If Not DeleteAssoCommissionInfo(dtDept.Rows(i).Item("pRowID")) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete the Commission for the Department!")
                            Return False
                        End If

                        ' Delete from Business Projection Records
                        If Not DeleteAssoBusinessProjectionInfo(strFinYearID, dtDept.Rows(i).Item("pRowID")) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete the Business Projection for the Department!")
                            Return False
                        End If

                        'OverHead Delete Start-----------------------------------------------------------------------------------16 Dec 14 By DK
                        If Not SaveDepartmentwiseOverhead(1, Trim(dtDept.Rows(i).Item("pRowID")), sOverHeadstring, strpRowID) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete Export and Vendor Overheads Record!")
                            Return False
                        End If
                        'OverHead Delete End-----------------------------------------------------------------------------------16 Dec 14 By DK


                        If Not SaveDepartmentwiseCommissionSetting(1, Trim(dtDept.Rows(i).Item("pRowID")), sCommissionSetting, strpRowID) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete Department wise Commission Setting Record!")
                            Return False
                        End If

                        Qry = "Delete AssoDepartment " & _
                            " Where pRowID='" & dtDept.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtDept.Rows(i).Item("pRowID"), "Deletion of Department", "Associate") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete the Department record!")
                            Return False
                        End If

                        ' In case of Virtual Department
                        If dtDept.Rows(i).Item("DeptID") = "000" Then
                            Qry = "Update AssoHeader Set VirtualDeptID = NULL " & _
                              " Where pRowID='" & strpRowID & "'"
                            If CommonFxn.ExecuteQuery(Qry, dtDept.Rows(i).Item("pRowID"), "Deletion of Virtual Department", "Associate") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Delete the Virtual Department record!")
                                Return False
                            End If
                        End If

                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetDepartmentDetails() As Boolean
            Dim drDeptDetail(), drDeptNew As DataRow
            Dim arrDept(), arrRowDept() As String
            Dim intCount As Integer
            Dim dblBussProj As Double
            If Trim(Request("hdDepartment_Save")) = "" Then Return False

            arrRowDept = Split(Trim(Request("hdDepartment_Save")), "~")
            If IsNothing(arrRowDept) Then Return False

            dblBussProj = 0
            For intCount = 0 To arrRowDept.Length - 1
                arrDept = Split(arrRowDept(intCount), "|")
                If arrDept.Length < 8 Then ReDim Preserve arrRowDept(7)
                drDeptDetail = dtDept.Select("pRowID = '" & Trim(arrDept(0)) & "' ")

                If drDeptDetail.Length < 1 Then
                    drDeptNew = dtDept.NewRow()
                    drDeptNew.Item("pRowID") = ""
                    drDeptNew.Item("DeptID") = Trim(arrDept(1))
                    drDeptNew.Item("DeptDescr") = Trim(arrDept(2))
                    drDeptNew.Item("IsSelected") = Val(arrDept(3))

                    drDeptNew.Item("DeptTeamMode") = 0 : drDeptNew.Item("DeptTeamDirty") = 0
                    drDeptNew.Item("DeptTeamID") = "" : drDeptNew.Item("DeptTeamName") = ""

                    drDeptNew.Item("DeptCommissionsMode") = 0 : drDeptNew.Item("DeptCommissionsDirty") = 0
                    drDeptNew.Item("DeptCommissionsPage") = 0 : drDeptNew.Item("DeptCommissionsLeadTime") = 0 : drDeptNew.Item("DeptCommissionDs") = ""

                    drDeptNew.Item("BusinessProjection") = 0 : drDeptNew.Item("BussProjDirty") = 0

                    drDeptNew.Item("Freights") = Val(arrDept(8))
                    drDeptNew.Item("OverHeads") = Trim(arrDept(9)) & IIf(Trim(arrDept(9)) <> "", "!", "") & Trim(arrDept(10))
                    drDeptNew.Item("CommissionSetting") = Trim(arrDept(11))
                    dtDept.Rows.Add(drDeptNew)

                    GetDepartmentDetails = True
                Else
                    If drDeptDetail(0).Item("DeptID") <> Trim(arrDept(1)) _
                            Or drDeptDetail(0).Item("DeptDescr") <> Trim(arrDept(2)) _
                            Or drDeptDetail(0).Item("IsSelected") <> Val(arrDept(3)) Then

                        drDeptDetail(0).Item("DeptID") = Trim(arrDept(1))
                        drDeptDetail(0).Item("DeptDescr") = Trim(arrDept(2))
                        drDeptDetail(0).Item("IsSelected") = Val(arrDept(3))
                        GetDepartmentDetails = True
                    End If

                    If Val(drDeptDetail(0).Item("Freights")) <> Val(arrDept(8)) _
                            Or drDeptDetail(0).Item("OverHeads") <> Trim(arrDept(9)) _
                            Or drDeptDetail(0).Item("Taxes") <> Trim(arrDept(10)) _
                            Or drDeptDetail(0).Item("CommissionSetting") <> Trim(arrDept(11)) Then

                        drDeptDetail(0).Item("Freights") = Val(arrDept(8))
                        drDeptDetail(0).Item("OverHeads") = Trim(arrDept(9)) & IIf(Trim(arrDept(9)) <> "", "!", "") & Trim(arrDept(10))
                        drDeptDetail(0).Item("CommissionSetting") = Trim(arrDept(11))
                        GetDepartmentDetails = True
                    End If

                    If drDeptDetail(0).Item("DeptTeamMode") = 2 _
                            And drDeptDetail(0).Item("DeptTeamID") <> Trim(arrDept(4)) Then

                        drDeptDetail(0).Item("DeptTeamID") = Trim(arrDept(4))
                        drDeptDetail(0).Item("DeptTeamDirty") = 1
                        GetDepartmentDetails = True
                    End If

                    If drDeptDetail(0).Item("DeptCommissionsMode") = 2 _
                            And (drDeptDetail(0).Item("DeptCommissionsPage") <> Val(arrDept(5)) _
                            Or drDeptDetail(0).Item("DeptCommissionsLeadTime") <> Val(arrDept(6))) Then

                        drDeptDetail(0).Item("DeptCommissionsPage") = Val(arrDept(5))
                        drDeptDetail(0).Item("DeptCommissionsLeadTime") = Val(arrDept(6))
                        drDeptDetail(0).Item("DeptCommissionsDirty") = 1
                        GetDepartmentDetails = True
                    End If

                    If drDeptDetail(0).Item("BusinessProjection") <> Val(arrDept(7)) Then
                        drDeptDetail(0).Item("BusinessProjection") = Val(arrDept(7))
                        drDeptDetail(0).Item("BussProjDirty") = 1
                        GetDepartmentDetails = True
                    End If
                    dblBussProj += drDeptDetail(0).Item("BusinessProjection")
                End If
            Next
            If dtHdr.Rows(0).Item("BusinessProjection") <> dblBussProj Then
                dtHdr.Rows(0).Item("BusinessProjection") = dblBussProj
                dtHdr.Rows(0).Item("BussProjDirty") = 1
            End If
        End Function
        Private Function SaveDepartmentwiseOverhead(ByVal iMethodType As Integer, ByVal AssoDepartment_RowID As String, ByVal AssoDepartment_OverHead As String, ByVal AssoHeader_RowID As String) As Boolean
            Dim Query, AssoOverHead_ROWID, arrMainOverhead(), arrSubOverhead() As String
            Dim oRow_ROWID, oRow_GENID As String

            If AssoDepartment_OverHead = "" Then Return True

            arrMainOverhead = AssoDepartment_OverHead.Split("!")

            If arrMainOverhead.Length > 0 Then
                For M_Array = 0 To arrMainOverhead.Length - 1

                    If arrMainOverhead(M_Array) = "" Then Continue For

                    arrSubOverhead = arrMainOverhead(M_Array).Split("^") 'Sub Array Start
                    If arrSubOverhead.Length > 5 Then

                        oRow_GENID = arrSubOverhead(1)
                        oRow_ROWID = arrSubOverhead(0)

                        If iMethodType = 0 And oRow_ROWID.Substring(0, 3) = "New" And Val(arrSubOverhead(5)) = 1 Then
                            AssoOverHead_ROWID = CommonFxn.GenerateNewID("AssoOverHead")
                            Query = "Insert Into AssoOverHead (pRowID,LocID,AssoHeader_ID,AssoDepartment_ID,ComponentType,ComponentID,SeqNo,ComponentFormula,ComponentValue,recDirty,recEnable,recUser,recAddUser,recAddDt,recDt)"
                            Query &= "Values("
                            Query &= " '" & AssoOverHead_ROWID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & AssoHeader_RowID & "'," & IIf(AssoDepartment_RowID = "" OrElse AssoDepartment_RowID = "000", "NULL", " '" & AssoDepartment_RowID & "'") & ", "
                            Query &= "'" & Val(oRow_GENID) & "', '" & arrSubOverhead(2) & "'," & (M_Array + 1) & "," & Val(arrSubOverhead(3)) & "," & Val(arrSubOverhead(4)) & ", "
                            Query &= "1,1, '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "',Getdate(),Getdate()"
                            Query &= ")"

                            If CommonFxn.ExecuteQuery(Query, AssoOverHead_ROWID, "Insertion", "DepartmentWise OverHead") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                Return False
                            End If

                        Else
                            Query = "Select pRowID from AssoOverHead Where pRowID='" & oRow_ROWID & "' "
                            dsDepartmentOverHead = CommonFxn.GetData(Query)

                            If IsNothing(dsDepartmentOverHead) Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                Return False
                            End If

                            If dsDepartmentOverHead.Tables(0).Rows.Count > 0 Then

                                If Val(arrSubOverhead(5)) = 1 And iMethodType = 0 Then
                                    Query = "Update AssoOverHead Set "
                                    Query &= "ComponentFormula=" & Val(arrSubOverhead(3)) & ","
                                    Query &= "ComponentValue=" & Val(arrSubOverhead(4)) & ", "
                                    Query &= "recUser='" & CommonFxn.User.ID & "',"
                                    Query &= "recDt=Getdate(), recDirty=1,recEnable=1 "
                                    Query &= " Where "
                                    Query &= " pRowID='" & oRow_ROWID & "' "

                                    If CommonFxn.ExecuteQuery(Query, oRow_ROWID, "Update DepartmentWise Overheads") < 0 Then
                                        CommonFxn.ExecuteQuery("RollBack Tran")
                                        Return False
                                    End If
                                Else
                                    Query = "Delete AssoOverHead Where pRowID='" & oRow_ROWID & "' "
                                    If CommonFxn.ExecuteQuery(Query, oRow_ROWID, "Delete DepartmentWise Overheads") < 0 Then
                                        CommonFxn.ExecuteQuery("RollBack Tran")
                                        Return False
                                    End If
                                End If

                            End If

                        End If

                    End If

                Next

            End If

            Return True
        End Function

        Private Function SaveDepartmentwiseCommissionSetting(ByVal iMethodType As Integer, ByVal AssoDepartment_RowID As String, ByVal AssoDepartment_CommSetting As String, ByVal AssoHeader_RowID As String) As Boolean
            Dim Query, AssoOverHead_ROWID, arrMainCommSetting(), arrSubCommSetting() As String
            Dim oRow_ROWID As String
            Dim ds As DataSet

            If AssoDepartment_CommSetting = "" Then Return True

            arrMainCommSetting = AssoDepartment_CommSetting.Split("!")

            If arrMainCommSetting.Length > 0 Then
                For M_Array = 0 To arrMainCommSetting.Length - 1

                    If arrMainCommSetting(M_Array) = "" Then Continue For

                    arrSubCommSetting = arrMainCommSetting(M_Array).Split("^") 'Sub Array Start
                    If arrSubCommSetting.Length > 5 Then

                        oRow_ROWID = arrSubCommSetting(0)

                        If iMethodType = 0 And oRow_ROWID.Substring(0, 3) = "New" Then
                            AssoOverHead_ROWID = CommonFxn.GenerateNewID("AssoDeptCommissionSetting")
                            Query = "Insert Into AssoDeptCommissionSetting (pRowID, LocID, AssoID, DeptID, CommType, CommValue, CommFormula, BusinessProjection1, " & _
                                " BusinessProjection2, EffectiveDateFrom, EffectiveDateTo, ApplyDateType, recEnable, recUser)" & _
                                " Values(" & _
                                " '" & AssoOverHead_ROWID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & AssoHeader_RowID & "'," & IIf(AssoDepartment_RowID = "" OrElse AssoDepartment_RowID = "000", "NULL", " '" & AssoDepartment_RowID & "'") & ", " & _
                                " '" & Val(arrSubCommSetting(2)) & "', '" & Val(arrSubCommSetting(1)) & "'," & Val(arrSubCommSetting(8)) & "," & Val(arrSubCommSetting(3)) & ", " & _
                                " '" & Val(arrSubCommSetting(4)) & "', " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CDate(arrSubCommSetting(5)))) & "," & _
                                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CDate(arrSubCommSetting(6)))) & ", " & Val(arrSubCommSetting(7)) & "," & Val(arrSubCommSetting(9)) & ", " & _
                                " '" & CommonFxn.User.ID & "'" & _
                                " )"

                            If CommonFxn.ExecuteQuery(Query, AssoOverHead_ROWID, "Insertion", "DepartmentWise Commission Setting") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                Return False
                            End If

                        Else
                            Query = "Select pRowID from AssoDeptCommissionSetting Where pRowID='" & oRow_ROWID & "' "
                            ds = CommonFxn.GetData(Query)

                            If IsNothing(ds) Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                Return False
                            End If

                            If ds.Tables(0).Rows.Count > 0 Then

                                If iMethodType = 0 Then
                                    Query = "Update AssoDeptCommissionSetting Set " & _
                                        "   CommFormula = " & Val(arrSubCommSetting(8)) & "," & _
                                        "   CommValue = " & Val(arrSubCommSetting(1)) & ", " & _
                                        "   CommType = " & Val(arrSubCommSetting(2)) & ", " & _
                                        "   BusinessProjection1 = " & Val(arrSubCommSetting(3)) & ", " & _
                                        "   BusinessProjection2 = " & Val(arrSubCommSetting(4)) & ", " & _
                                        "   EffectiveDateFrom = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CDate(arrSubCommSetting(5)))) & ", " & _
                                        "   EffectiveDateTo = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CDate(arrSubCommSetting(6)))) & ", " & _
                                        "   ApplyDateType = " & Val(arrSubCommSetting(7)) & ", " & _
                                        "   recUser = '" & CommonFxn.User.ID & "'," & _
                                        "   recDt = Getdate(), " & _
                                        "   recEnable = " & Val(arrSubCommSetting(9)) & _
                                        " Where pRowID = '" & oRow_ROWID & "' "

                                    If CommonFxn.ExecuteQuery(Query, oRow_ROWID, "Update DepartmentWise Commission Setting") < 0 Then
                                        CommonFxn.ExecuteQuery("RollBack Tran")
                                        Return False
                                    End If
                                Else
                                    Query = "Delete AssoDeptCommissionSetting Where pRowID='" & oRow_ROWID & "' "
                                    If CommonFxn.ExecuteQuery(Query, oRow_ROWID, "Delete DepartmentWise Commission Setting") < 0 Then
                                        CommonFxn.ExecuteQuery("RollBack Tran")
                                        Return False
                                    End If
                                End If

                            End If

                        End If

                    End If

                Next

            End If

            Return True
        End Function
#End Region

#Region " Compliance Details "
        Private Function SaveComplianceDetails() As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String

            For i = 0 To dtCustCompliance.Rows.Count - 1
                If Trim(dtCustCompliance.Rows(i).Item("pRowID")) = "" Then
                    If Val(dtCustCompliance.Rows(i).Item("IsSelected")) = 1 Then
                        strNewID = CommonFxn.GenerateNewID("AssoCustomerCompliance")
                        Qry = "Insert into AssoCustomerCompliance " & _
                            " (pRowID, LocID, AssoID, AssoMainID, ComplianceRowID, ComplianceRateID, recDirty, recEnable, recUser) " & _
                            " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strpRowID & "', " & _
                            " '" & strAssociateTypeID & "', " & _
                            " " & IIf(Trim(dtCustCompliance.Rows(i).Item("ComplianceRowID")) = "", "Null", "'" & Trim(dtCustCompliance.Rows(i).Item("ComplianceRowID")) & "'") & ", " & _
                            " " & IIf(Trim(dtCustCompliance.Rows(i).Item("ComplianceRateID")) = "", "Null", "'" & Trim(dtCustCompliance.Rows(i).Item("ComplianceRateID")) & "'") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry, strNewID, "Insertion", "Associate Compliance") < 0 Then
                            strNewID = ""
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not insert the Compliance Record!")
                            Return False
                        End If
                    End If
                Else
                    If Val(dtCustCompliance.Rows(i).Item("IsSelected")) = 1 Then
                        Qry = "Update AssoCustomerCompliance Set " & _
                            " ComplianceRowID=" & IIf(Trim(dtCustCompliance.Rows(i).Item("ComplianceRowID")) = "", "null", "'" & Trim(dtCustCompliance.Rows(i).Item("ComplianceRowID")) & "'") & ", " & _
                            " ComplianceRateID=" & IIf(Trim(dtCustCompliance.Rows(i).Item("ComplianceRateID")) = "", "null", "'" & Trim(dtCustCompliance.Rows(i).Item("ComplianceRateID")) & "'") & ", " & _
                            " recEnable = 1, recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & dtCustCompliance.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtCustCompliance.Rows(i).Item("pRowID"), "Updation of Compliance", "Associate") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update the Compliance record!")
                            Return False
                        End If
                    Else
                        Qry = "Delete AssoCustomerCompliance " & _
                            " Where pRowID='" & dtCustCompliance.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtCustCompliance.Rows(i).Item("pRowID"), "Updation of Compliance", "Associate") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update the Compliance record!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetComplianceDetails() As Boolean
            Dim drCompDetail(), drCompNew As DataRow
            Dim arrComp(), arrRowComp() As String
            Dim intCount As Integer

            If Request("hdCompliance_Save") = "" Then Return False
            arrRowComp = Split(Request("hdCompliance_Save"), "~")
            If IsNothing(arrRowComp) Then Return False

            For intCount = 0 To arrRowComp.Length - 1
                arrComp = Split(arrRowComp(intCount), "|")
                If arrComp.Length < 6 Then ReDim Preserve arrRowComp(5)
                If Trim(arrComp(0)) = "" Then
                    drCompDetail = dtCustCompliance.Select("pRowID = 'UnDefined'")
                Else
                    drCompDetail = dtCustCompliance.Select("pRowID='" & Trim(arrComp(0)) & "'")
                End If
                If drCompDetail.Length = 0 Then
                    drCompNew = dtCustCompliance.NewRow()
                    drCompNew.Item("pRowID") = ""
                    drCompNew.Item("ComplianceRowID") = Trim(arrComp(1))
                    drCompNew.Item("CompDescr") = Trim(arrComp(2))
                    drCompNew.Item("ComplianceRateID") = Trim(arrComp(3))
                    drCompNew.Item("SignDescr") = Trim(arrComp(4))
                    drCompNew.Item("IsSelected") = Val(arrComp(5))
                    dtCustCompliance.Rows.Add(drCompNew)
                    GetComplianceDetails = True
                Else
                    If drCompDetail(0).Item("ComplianceRowID") <> Trim(arrComp(1)) _
                            Or drCompDetail(0).Item("CompDescr") <> Trim(arrComp(2)) _
                            Or drCompDetail(0).Item("ComplianceRateID") <> Trim(arrComp(3)) _
                            Or drCompDetail(0).Item("SignDescr") <> Trim(arrComp(4)) _
                            Or drCompDetail(0).Item("IsSelected") <> Val(arrComp(5)) Then
                        drCompDetail(0).Item("ComplianceRowID") = Trim(arrComp(1))
                        drCompDetail(0).Item("CompDescr") = Trim(arrComp(2))
                        drCompDetail(0).Item("ComplianceRateID") = Trim(arrComp(3))
                        drCompDetail(0).Item("SignDescr") = Trim(arrComp(4))
                        drCompDetail(0).Item("IsSelected") = Val(arrComp(5))
                        GetComplianceDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Links "
        Private Function SaveAssoLinks() As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String
            For i = 0 To dtAssoLink.Rows.Count - 1
                If Trim(dtAssoLink.Rows(i).Item("pRowID")) = "" Then
                    strNewID = CommonFxn.GenerateNewID("AssoLink")
                    Qry = "Insert into AssoLink " & _
                        " (pRowID, LocID, AssoID, AssoType, LinkType, WebUrl, recDirty, recEnable, recUser) " & _
                        " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strpRowID & "', " & _
                        " '" & strAssociateTypeID & "', " & _
                        " '" & dtAssoLink.Rows(i).Item("LinkTypeID") & "'," & _
                        " '" & Replace(dtAssoLink.Rows(i).Item("Link"), "'", "''") & "', " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(Qry, strNewID, "Insertion", "Associate Links") < 0 Then
                        strNewID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert the Asso Link Record!")
                        Return False
                    End If
                Else
                    Qry = "Update AssoLink Set " & _
                            " WebUrl=" & IIf(Trim(dtAssoLink.Rows(i).Item("Link")) = "", "null", "'" & Trim(dtAssoLink.Rows(i).Item("Link")) & "'") & " " & _
                            " Where pRowID='" & dtAssoLink.Rows(i).Item("pRowID") & "'"
                    If CommonFxn.ExecuteQuery(Qry, dtAssoLink.Rows(i).Item("pRowID"), "Updation of AssoLink", "Associate") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Update the Asso link record!")
                        Return False
                    End If
                End If
            Next
            Return True
        End Function

        Private Function GetAssoLinks() As Boolean
            Dim arrRowLink() As String
            Dim intCount As Integer
            If Request("HdLinks") = "" Then Return False
            arrRowLink = Split(Request("HdLinks"), "~")
            If IsNothing(arrRowLink) Then Return False
            For intCount = 0 To dtAssoLink.Rows.Count - 1
                If Trim(dtAssoLink.Rows(intCount).Item("Link")) <> Trim(arrRowLink(intCount)) Then
                    dtAssoLink.Rows(intCount).Item("Link") = Trim(arrRowLink(intCount))
                    GetAssoLinks = True
                End If
            Next
        End Function
#End Region

#Region " Vendor's Main Clients Details "
        Private Function SaveVendorsMainClientsDetails() As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String

            For i = 0 To dtVendor.Rows.Count - 1
                If Trim(dtVendor.Rows(i).Item("pRowID")) = "" Then          ' Insert
                    If Val(dtVendor.Rows(i).Item("IsSelected")) = 1 And Trim(dtVendor.Rows(i).Item("ClientName")) <> "" Then
                        strNewID = CommonFxn.GenerateNewID("AssoVendorDetails")
                        Qry = "Insert into AssoVendorDetails " & _
                            " (pRowID, LocID, AssoID, AssoMainID, ClientName, USTurnover, " & _
                            " TurnoverYear, recDirty, recEnable, recUser) " & _
                            " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strpRowID & "', " & _
                            " '" & strAssociateTypeID & "', " & _
                            " '" & Replace(Trim(dtVendor.Rows(i).Item("ClientName")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtVendor.Rows(i).Item("USTurnover")), "'", "''") & "', " & _
                            " " & dtVendor.Rows(i).Item("TurnoverYear") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry, strNewID, "Insertion", "Associate VendorDetails") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not insert the Vendor Details Record!")
                            Return False
                        End If
                    End If
                Else
                    If Val(dtVendor.Rows(i).Item("IsSelected")) = 1 And Trim(dtVendor.Rows(i).Item("ClientName")) <> "" Then    ' Update
                        Qry = "Update AssoVendorDetails Set " & _
                            " ClientName='" & Replace(Trim(dtVendor.Rows(i).Item("ClientName")), "'", "''") & "', " & _
                            " USTurnover='" & Replace(Trim(dtVendor.Rows(i).Item("USTurnover")), "'", "''") & "', " & _
                            " TurnoverYear = " & dtVendor.Rows(i).Item("TurnoverYear") & ", " & _
                            " recEnable = 1, recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & dtVendor.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtVendor.Rows(i).Item("pRowID"), "Updation of VendorDetails", "Associate") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update the Vendor Details record!")
                            Return False
                        End If
                    Else                                                    ' Delete
                        Qry = "Delete AssoVendorDetails " & _
                            " Where pRowID='" & dtVendor.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtVendor.Rows(i).Item("pRowID"), "Deletion of VendorDetails", "Associate") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete the Vendor Details record!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetVendorsMainClientsDetails() As Boolean
            Dim drVenDetail(), drVenNew As DataRow
            Dim arrVen(), arrRowVen() As String
            Dim intCount As Integer
            If Trim(Request("hdVendorDetails_Save")) = "" Then Return False
            arrRowVen = Split(Trim(Request("hdVendorDetails_Save")), "~")

            If IsNothing(arrRowVen) Then Return False

            For intCount = 0 To arrRowVen.Length - 1
                arrVen = Split(arrRowVen(intCount), "|")
                If arrVen.Length < 4 Then ReDim Preserve arrRowVen(5)
                drVenDetail = dtVendor.Select("pRowID='" & Trim(arrVen(0)) & "'")

                If drVenDetail.Length = 0 Then
                    drVenNew = dtVendor.NewRow()
                    drVenNew.Item("pRowID") = ""
                    drVenNew.Item("ClientName") = Trim(arrVen(1))
                    drVenNew.Item("USTurnover") = Trim(arrVen(2))
                    drVenNew.Item("TurnoverYear") = Val(arrVen(3))
                    drVenNew.Item("IsSelected") = Val(arrVen(4))
                    dtVendor.Rows.Add(drVenNew)
                    GetVendorsMainClientsDetails = True
                Else
                    If drVenDetail(0).Item("ClientName") <> Trim(arrVen(1)) _
                            Or drVenDetail(0).Item("USTurnover") <> Trim(arrVen(2)) _
                            Or drVenDetail(0).Item("TurnoverYear") <> Val(arrVen(3)) _
                            Or drVenDetail(0).Item("IsSelected") <> Val(arrVen(4)) Then
                        drVenDetail(0).Item("ClientName") = Trim(arrVen(1))
                        drVenDetail(0).Item("USTurnover") = Trim(arrVen(2))
                        drVenDetail(0).Item("TurnoverYear") = Val(arrVen(3))
                        drVenDetail(0).Item("IsSelected") = Val(arrVen(4))
                        GetVendorsMainClientsDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Color Code Information "
        Private Function SaveColorInformation() As Boolean
            Dim Qry As String
            Dim intOLdColorID As Integer

            Qry = "Select NewcolorID, OldcolorID From AssoColor  " & _
                  " Where pRowID = (select Max(pRowiD) From AssoColor " & _
                  " Where AssoID = '" & Trim(strpRowID) & "') "

            dsAssoInfo = CommonFxn.GetData(Qry)

            If dsAssoInfo.Tables(0).Rows.Count <> 0 Then
                intOLdColorID = dsAssoInfo.Tables(0).Rows(0).Item("NewColorId")
            Else
                blnStrChangeColorCode = True
            End If

            If blnStrChangeColorCode Then
                'Generate strpRowID
                Dim remarks As String = ""
                remarks = Request("hdColorRemarks")
                strColorID = CommonFxn.GenerateNewID("AssoColor")
                Qry = " Insert into AssoColor(pRowID,LocID,AssoID,AssoType,NewColorID,OldColorID,recDirty,RecEnable, " & _
                      "RecUser,RecAddDt,RecDt,Remarks ) " & _
                      " Values ('" & strColorID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & strpRowID & "', " & _
                      "'" & strAssociateTypeID & "'," & dtHdr.Rows(0).Item("ColorID") & ", " & _
                      " " & IIf(dsAssoInfo.Tables(0).Rows.Count <> 0, intOLdColorID, "Null") & "," & _
                      "1, 1, '" & CommonFxn.User.ID & "',getDate(),GetDate(),'" & remarks & "')"
                If CommonFxn.ExecuteQuery(Qry, strColorID, "Insertion", "AssoColor") < 0 Then
                    strColorID = ""
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not insert the Color record!")
                    Return False
                End If
            End If
            Return True
        End Function
#End Region

#Region " Associated Team "
        Private Function SaveAssoTeamInfo(ByVal drDept As DataRow) As Boolean
            If InStr("__01__02__", "_" & strAssociateTypeID & "_") < 1 Then Return True

            If drDept.Item("DeptTeamMode") <> 2 Or drDept.Item("DeptTeamDirty") <> 1 Then Return True

            ' -- Delete Teams --------------------------------
            If Not DeleteAssoTeamInfo(drDept.Item("pRowID")) Then Return False
            ' -------------------------------------------------

            ' -- Insert Teams --------------------------------
            If Not UpdateAssoTeamInfo(drDept.Item("DeptTeamID"), drDept.Item("pRowID")) Then Return False
            ' -------------------------------------------------
            Return True
        End Function
        Private Function SaveAssoTeamInfo() As Boolean
            If InStr("__01__02__", "_" & strAssociateTypeID & "_") < 1 Or InStr("__000__100__", "_" & strTeamDef & "_") < 1 Then Return True
            If dtTeamInfo.Rows.Count < 1 Then Return True

            If dtTeamInfo.Rows(0).Item("recDirty") <> 1 Then Return True

            ' -- Delete Teams --------------------------------
            If Not DeleteAssoTeamInfo() Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not reset The Team Association!")
                Return False
            End If
            ' -------------------------------------------------

            ' -- Insert Teams --------------------------------
            If Not UpdateAssoTeamInfo(dtTeamInfo.Rows(0).Item("SubTeamID")) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not update The Team Association!")
                Return False
            End If
            ' -------------------------------------------------
            Return True
        End Function
        Private Function UpdateAssoTeamInfo(ByVal strSubTeamID As String, Optional ByVal strDeptID As String = "", Optional ByVal strProdID As String = "") As Boolean
            Dim Qry, strNewID As String

            If Trim(strSubTeamID) = "" Then Return True
            ' -- Insert Teams --------------------------------
            strNewID = CommonFxn.GenerateNewID("TeamAssociate")
            Qry = "Insert into TeamAssociate ( pRowID, LocID, AssoID, AssoMainID, " & _
                " DeptID, AssProdRowID, SubTeamID, recDirty, recEnable, recUser ) " & _
                " Values ( '" & Trim(strNewID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Trim(strpRowID) & "', '" & Trim(strAssociateTypeID) & "', " & _
                " " & IIf(Trim(strDeptID) = "", "Null", "'" & Trim(strDeptID) & "'") & ", " & _
                " " & IIf(Trim(strProdID) = "", "Null", "'" & Trim(strProdID) & "'") & ", " & _
                " '" & Trim(strSubTeamID) & "', " & _
                " 1, 1, '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' -------------------------------------------------
            Return True
        End Function
        Private Function DeleteAssoTeamInfo(Optional ByVal strDeptID As String = "") As Boolean
            Dim Qry As String

            ' -- Delete Teams --------------------------------
            Qry = " Delete TeamAssociate " & _
                " Where AssoID = '" & strpRowID & "' And AssoMainID = '" & strAssociateTypeID & "' "
            If Trim(strDeptID) <> "" Then Qry &= " And DeptID = '" & Trim(strDeptID) & "'"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' -------------------------------------------------
            Return True
        End Function
        Private Function GetAssoTeamInfo() As Boolean
            Dim drAssoTeamDetail(), drAssoTeamNew As DataRow
            If InStr("__01__02__", "_" & strAssociateTypeID & "_") < 1 Or InStr("__000__100__", "_" & strTeamDef & "_") < 1 Then Return False

            drAssoTeamDetail = dtTeamInfo.Select("DeptID = '' And ProdID = ''")
            If drAssoTeamDetail.Length < 1 Then
                If Trim(Request("hdAssoTeam")) <> "" Then
                    drAssoTeamNew = dtTeamInfo.NewRow()
                    drAssoTeamNew.Item("pRowID") = ""
                    drAssoTeamNew.Item("DeptID") = ""
                    drAssoTeamNew.Item("ProdID") = ""
                    drAssoTeamNew.Item("SubTeamID") = Trim(Request("hdAssoTeam"))
                    drAssoTeamNew.Item("TeamName") = ""
                    drAssoTeamNew.Item("recDirty") = 1
                    dtTeamInfo.Rows.Add(drAssoTeamNew)
                    GetAssoTeamInfo = True
                End If
            Else
                If drAssoTeamDetail(0).Item("SubTeamID") <> Trim(Request("hdAssoTeam")) Then
                    drAssoTeamDetail(0).Item("SubTeamID") = Trim(Request("hdAssoTeam"))
                    drAssoTeamDetail(0).Item("recDirty") = 1
                    GetAssoTeamInfo = True
                End If
            End If

        End Function
#End Region

#Region " Associate Commission Information "
        Private Function SaveAssoCommissionInfo(ByVal drDept As DataRow) As Boolean
            If InStr("__01__02__", "_" & strAssociateTypeID & "_") < 1 Then Return True
            If drDept.Item("DeptCommissionsMode") <> 2 Or drDept.Item("DeptCommissionsDirty") <> 1 Then Return True

            ' -- Delete Commission Record ----------------------------
            If Not DeleteAssoCommissionInfo(drDept.Item("pRowID")) Then Return False
            ' -------------------------------------------------

            ' -- Insert Commission Record ----------------------------
            If Not UpdateAssoCommissionInfo(drDept.Item("DeptCommissionsPage"), drDept.Item("DeptCommissionsLeadTime"), drDept.Item("pRowID")) Then Return False
            ' -------------------------------------------------
            Return True
        End Function
        Private Function SaveAssoCommissionInfo() As Boolean
            If InStr("__01__02__", "_" & strAssociateTypeID & "_") < 1 Or InStr("__000__100__", "_" & strCommDef & "_") < 1 Then Return True
            If dtCommInfo.Rows.Count < 1 Then Return True

            If dtCommInfo.Rows(0).Item("recDirty") <> 1 Then Return True

            ' -- Delete Commission Record ----------------------------
            If Not DeleteAssoCommissionInfo() Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not reset the Commission information!")
                Return False
            End If
            ' -------------------------------------------------

            ' -- Insert Commission Record ----------------------------
            If Not UpdateAssoCommissionInfo(dtCommInfo.Rows(0).Item("Commissions"), dtCommInfo.Rows(0).Item("LeadTime")) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not update the Commission information!")
                Return False
            End If
            ' -------------------------------------------------
            Return True
        End Function
        Private Function UpdateAssoCommissionInfo(ByVal dblCommRate As Double, ByVal CommLeadTime As Integer, Optional ByVal strDeptID As String = "", Optional ByVal strProdID As String = "") As Boolean
            Dim Qry, strNewID As String

            If dblCommRate <= 0 Or CommLeadTime < 0 Then Return True
            ' -- Insert Commission ---------------------------
            strNewID = CommonFxn.GenerateNewID("CommissionsAssociate")
            Qry = "Insert into CommissionsAssociate ( pRowID, LocID, AssoID, AssoMainID, " & _
                " DeptID, AssProdRowID, Commissions, LeadTime, recDirty, recEnable, recUser ) " & _
                " Values ( '" & Trim(strNewID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Trim(strpRowID) & "', '" & Trim(strAssociateTypeID) & "', " & _
                " " & IIf(Trim(strDeptID) = "", "Null", "'" & Trim(strDeptID) & "'") & ", " & _
                " " & IIf(Trim(strProdID) = "", "Null", "'" & Trim(strProdID) & "'") & ", " & _
                " " & dblCommRate & ", " & CommLeadTime & ", " & _
                " 1, 1, '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' -------------------------------------------------
            Return True
        End Function
        Private Function DeleteAssoCommissionInfo(Optional ByVal strDeptID As String = "") As Boolean
            Dim Qry As String

            ' -- Delete Commisssion --------------------------
            Qry = " Delete CommissionsAssociate " & _
                " Where AssoID = '" & strpRowID & "' And AssoMainID = '" & strAssociateTypeID & "' "
            If Trim(strDeptID) <> "" Then Qry &= " And DeptID = '" & Trim(strDeptID) & "'"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' -------------------------------------------------
            Return True
        End Function
        Private Function GetAssoCommissionInfo() As Boolean
            Dim drAssoCommDetail(), drAssoCommNew As DataRow
            If Not blnCommissionEdit _
                    Or InStr("__01__02__", "_" & strAssociateTypeID & "_") < 1 _
                    Or InStr("__000__100__", "_" & strCommDef & "_") < 1 Then Return False

            drAssoCommDetail = dtCommInfo.Select("DeptID = '' And ProdID = ''")
            If drAssoCommDetail.Length < 1 Then
                If Val(Request("txtAssoCommissionsPage")) > 0 Or Val(Request("txtAssoCommissionsLeadTime")) Then
                    drAssoCommNew = dtCommInfo.NewRow()
                    drAssoCommNew.Item("pRowID") = ""
                    drAssoCommNew.Item("DeptID") = ""
                    drAssoCommNew.Item("ProdID") = ""
                    drAssoCommNew.Item("Commissions") = Val(Request("txtAssoCommissionsPage"))
                    drAssoCommNew.Item("LeadTime") = Val(Request("txtAssoCommissionsLeadTime"))
                    drAssoCommNew.Item("recDirty") = 1
                    dtCommInfo.Rows.Add(drAssoCommNew)
                    GetAssoCommissionInfo = True
                End If
            Else
                If drAssoCommDetail(0).Item("Commissions") <> Val(Request("txtAssoCommissionsPage")) _
                        Or drAssoCommDetail(0).Item("LeadTime") <> Val(Request("txtAssoCommissionsLeadTime")) Then
                    drAssoCommDetail(0).Item("Commissions") = Val(Request("txtAssoCommissionsPage"))
                    drAssoCommDetail(0).Item("LeadTime") = Val(Request("txtAssoCommissionsLeadTime"))
                    drAssoCommDetail(0).Item("recDirty") = 1
                    GetAssoCommissionInfo = True
                End If
            End If

        End Function
#End Region

#Region " Associate Business Projection Information "
        Private Function SaveAssoBusinessProjectionInfo(ByVal str1FinYrID As String, ByVal drDept As DataRow) As Boolean
            If Trim(strFinYearID) = "" Then Return True

            ' -- Delete Business Projection -------------------
            If Not DeleteAssoBusinessProjectionInfo(str1FinYrID, drDept.Item("pRowID")) Then Return False
            ' -------------------------------------------------

            ' -- Insert Business Projection -------------------
            If Not UpdateAssoBusinessProjectionInfo(str1FinYrID, drDept.Item("BusinessProjection"), drDept.Item("pRowID")) Then Return False
            ' -------------------------------------------------
            Return True
        End Function
        Private Function SaveAssoBusinessProjectionInfo(ByVal str1FinYrID As String) As Boolean
            If Trim(strFinYearID) = "" _
                Or dtHdr.Rows(0).Item("BussProjDirty") <> 1 Then Return True

            ' -- Delete Business Projection -------------------
            If Not DeleteAssoBusinessProjectionInfo(str1FinYrID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not reset the Busiess Projection information!")
                Return False
            End If
            ' -------------------------------------------------
            If dtDept.Rows.Count > 0 Then Return True

            ' -- Insert Business Projection -------------------
            If Not UpdateAssoBusinessProjectionInfo(str1FinYrID, dtHdr.Rows(0).Item("BusinessProjection")) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not update the Busiess Projection information!")
                Return False
            End If
            ' -------------------------------------------------
            Return True
        End Function
        Private Function UpdateAssoBusinessProjectionInfo(ByVal str0FinYrID As String, ByVal dblBusinessProjection As Double, Optional ByVal strDeptID As String = "") As Boolean
            Dim Qry, strNewID As String

            If dblBusinessProjection <= 0 Then Return True
            ' -- Insert Business Projection -------------------
            strNewID = CommonFxn.GenerateNewID("AssoBusinessProjection")
            Qry = "Insert into AssoBusinessProjection ( pRowID, LocID, AssoID, AssoMainID, " & _
                " DeptID, FinYrID, BusinessProjection, recDirty, recEnable, recUser ) " & _
                " Values ( '" & Trim(strNewID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Trim(strpRowID) & "', '" & Trim(strAssociateTypeID) & "', " & _
                " " & IIf(Trim(strDeptID) = "", "Null", "'" & Trim(strDeptID) & "'") & ", " & _
                " " & IIf(Trim(str0FinYrID) = "", "Null", "'" & Trim(str0FinYrID) & "'") & ", " & _
                " " & dblBusinessProjection & ", " & _
                " 1, 1, '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' -------------------------------------------------
            Return True
        End Function
        Private Function DeleteAssoBusinessProjectionInfo(ByVal str0FinYrID As String, Optional ByVal strDeptID As String = "") As Boolean
            Dim Qry As String

            ' -- Delete Business Projection -------------------
            Qry = " Delete AssoBusinessProjection " & _
                " Where AssoID = '" & strpRowID & "' And AssoMainID = '" & strAssociateTypeID & "' " & _
                "       And FinYrID = '" & str0FinYrID & "' "
            If Trim(strDeptID) <> "" Then Qry &= " And (DeptID = '" & Trim(strDeptID) & "' Or DeptID is null) "
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' -------------------------------------------------
            Return True
        End Function
#End Region

#Region "Asso Info "
        Private Function SaveAssoMachineInfo() As Boolean
            Dim i As Integer
            Dim strQry, strNewRowID, strDefaultRateID As String

            strNewRowID = "" : strDefaultRateID = ""
            For i = 0 To dtAssoMachineInfo.Rows.Count - 1
                If Val(dtAssoMachineInfo.Rows(i).Item("recDirty")) < 1 Then Continue For

                If Trim(dtAssoMachineInfo.Rows(i).Item("pRowID")) = "" Then ' Insert
                    If CommonFxn.DateCheck.DateToString(dtAssoMachineInfo.Rows(i).Item("EffectDate")) = "" OrElse Trim(dtAssoMachineInfo.Rows(i).Item("ActivityID")) = "" Then Continue For

                    strNewRowID = CommonFxn.GenerateNewID("AssoMachineInfo")
                    strQry = "INSERT INTO AssoMachineInfo (pRowID, LocID, AssoID, AssoType, EffectDate, ActivityID, AllocateQty, TotalQty, recEnable, recDirty, recUser, recAddDt, recDt) " & _
                        " Values ('" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & Trim(strpRowID) & "', '" & Trim(strAssociateTypeID) & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAssoMachineInfo.Rows(i).Item("EffectDate"))) & ", " & _
                        " '" & Trim(dtAssoMachineInfo.Rows(i).Item("ActivityID")) & "', " & _
                        " " & Val(dtAssoMachineInfo.Rows(i).Item("AllocateQty")) & ", " & Val(dtAssoMachineInfo.Rows(i).Item("TotalQty")) & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "', GETDATE(), GETDATE())"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert Asso Information!")
                        Return False
                    End If
                    dtAssoMachineInfo.Rows(i).Item("pRowID") = strNewRowID
                Else
                    strNewRowID = dtAssoMachineInfo.Rows(i).Item("pRowID")
                    If CommonFxn.DateCheck.DateToString(dtAssoMachineInfo.Rows(i).Item("EffectDate")) <> "" AndAlso Trim(dtAssoMachineInfo.Rows(i).Item("ActivityID")) <> "" Then       ' Update
                        strQry = "UPDATE AssoMachineInfo SET " & _
                            " EffectDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtAssoMachineInfo.Rows(i).Item("EffectDate"))) & ", " & _
                            " ActivityID = '" & Trim(dtAssoMachineInfo.Rows(i).Item("ActivityID")) & "', " & _
                            " AllocateQty = " & Val(dtAssoMachineInfo.Rows(i).Item("AllocateQty")) & ", TotalQty = " & Val(dtAssoMachineInfo.Rows(i).Item("TotalQty")) & ", " & _
                            " recDt = GETDATE(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & Trim(dtAssoMachineInfo.Rows(i).Item("pRowID")) & "' AND AssoID = '" & Trim(strpRowID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update Asso Information!")
                            Return False
                        End If
                    Else                                                    ' Delete
                        strQry = "DELETE AssoMachineInfo WHERE pRowID = '" & Trim(dtAssoMachineInfo.Rows(i).Item("pRowID")) & "' AND AssoID = '" & Trim(strpRowID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete Asso Information!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function

        Private Function GetAssoMachineInfo() As Boolean
            Dim blnDirty As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim iLoop As Integer
            If Trim(Request("hdAssoMachineInfo_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdAssoMachineInfo_Save")), "|!~")
            If IsNothing(arrRowVal) Then Return False
            blnDirty = False
            For iLoop = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(iLoop), "~!|")
                If arrVal.Length < 5 Then ReDim Preserve arrRowVal(4)
                drDtl = dtAssoMachineInfo.Select("pRowID='" & Trim(arrVal(0)) & "' ")

                If drDtl.Length = 0 Then
                    drNewRow = dtAssoMachineInfo.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("EffectDate") = CommonFxn.DateCheck.GetStringToDate(arrVal(1))
                    drNewRow.Item("ActivityID") = Trim(arrVal(2))
                    drNewRow.Item("AllocateQty") = Val(arrVal(3))
                    drNewRow.Item("TotalQty") = Val(arrVal(4))
                    drNewRow.Item("recDirty") = 1
                    dtAssoMachineInfo.Rows.Add(drNewRow)
                    blnDirty = True
                Else
                    drDtl(0).Item("EffectDate") = CommonFxn.DateCheck.GetStringToDate(arrVal(1))
                    drDtl(0).Item("ActivityID") = Trim(arrVal(2))
                    drDtl(0).Item("AllocateQty") = Val(arrVal(3))
                    drDtl(0).Item("TotalQty") = Val(arrVal(4))
                    drDtl(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function
#End Region
#End Region
#Region " Upload & Remove Style Image "
        Private Function UpLoadImage() As Boolean
            Dim strFile, strFileName, xtr(), strQry, strFileExtn As String

            ' -- Get File Name -----------------------------------
            strFile = inpfileup.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then Return True

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            ' ----------------------------------------------------

            ' -- Upload File -------------------------------------
            strFileName = strpRowID & "." & strFileExtn
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "Images\AssoImage\" & Trim(strFileName)
            On Error GoTo errFlg
            inpfileup.PostedFile.SaveAs(strFile)
            On Error GoTo 0
            ' ----------------------------------------------------

            ' -- Save File Name ----------------------------------
            strQry = " Update AssoHeader Set LogoImage = '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                " LogoExtn = '" & Replace(Trim(strFileExtn), "'", "''") & "',  " & _
                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strpRowID & "' "
            CommonFxn.ExecuteQuery(strQry)
            ' ----------------------------------------------------

            Return True
            Exit Function
errFlg:
            Return False
        End Function
        Protected Sub btnRemImage_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemImage.ServerClick
            Dim strQry As String

            strQry = " Update AssoHeader Set " & _
                      " LogoImage = '', LogoExtn = '',  " & _
                      " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                      " Where pRowID = '" & strpRowID & "' "

            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Asso Header", "AssoHeader") < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Remove the Image!")
                Exit Sub
            End If
            strImageFileName = ""
            intSaveSuccess = 1
            blnRefresh = True
        End Sub
#End Region
#Region " Client Side Script "
        Protected Function BuildClientSideScript_VendorDetails() As String

            Dim iLoop, iTurnOverYear, iSelected As Integer
            Dim strSomeScript, strPRowID, strClientName, strUSTurnOver As String

            strSomeScript = "" : strPRowID = "" : strClientName = "" : strUSTurnOver = ""
            iTurnOverYear = 0 : iSelected = 0
            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("VendorDetailsJS", "Scripts/VendorDetails.js")
            strSomeScript &= "VendorDetails_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtVendor.Rows.Count - 1
                strPRowID = Trim(dtVendor.Rows(iLoop).Item("pRowID"))
                strClientName = Replace(Trim(dtVendor.Rows(iLoop).Item("ClientName")), "'", "&#39;")
                strUSTurnOver = Replace(Trim(dtVendor.Rows(iLoop).Item("USTurnover")), "'", "&#39;")
                iTurnOverYear = Val(dtVendor.Rows(iLoop).Item("TurnoverYear"))
                iSelected = Val(dtVendor.Rows(iLoop).Item("IsSelected"))
                strSomeScript &= "VendorDetails_addItem('" & strPRowID & "','" & strClientName & "','" & strUSTurnOver & "'," & iTurnOverYear & "," & iSelected & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "VendorDetails_SetIndex(VendorDetails_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_AssoPenalties() As String

            Dim iLoop, iTurnOverYear, iSelected As Integer
            Dim strSomeScript, strPRowID, strPenaltySlab, strPenaltyPage As String

            strSomeScript = "" : strPRowID = "" : strPenaltySlab = "" : strPenaltyPage = ""
            iTurnOverYear = 0 : iSelected = 0
            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("AssoPenaltiesJS", "Scripts/AssoPenalties.js")
            strSomeScript &= "AssoPenalties_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtPenalties.Rows.Count - 1
                strPRowID = Trim(dtPenalties.Rows(iLoop).Item("pRowID"))
                strPenaltySlab = Format(dtPenalties.Rows(iLoop).Item("PenaltySlab"), "##0")
                strPenaltyPage = Format(dtPenalties.Rows(iLoop).Item("PenaltyPage"), "##0.##")
                iSelected = Val(dtPenalties.Rows(iLoop).Item("IsSelected"))
                strSomeScript &= "AssoPenalties_addItem('" & strPRowID & "','" & strPenaltySlab & "','" & strPenaltyPage & "'," & iSelected & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------   
            If iLoop = 0 Then strSomeScript &= "AssoPenalties_addItem('', '0', '0', 1);" & vbNewLine
            strSomeScript &= "AssoPenalties_CheckAssoPenalties();" & vbNewLine

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "AssoPenalties_SetIndex(AssoPenalties_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_Compliance() As String

            Dim iLoop, iTurnOverYear, iSelected As Integer
            Dim strSomeScript, strPRowID, strCompDescr, strComplianceRowID, strSignDescr, strComplianceRateID As String

            strSomeScript = "" : strPRowID = "" : strCompDescr = "" : strComplianceRowID = "" : strSignDescr = "" : strComplianceRateID = ""
            iTurnOverYear = 0 : iSelected = 0
            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ComplianceJS", "Scripts/Compliance.js")
            strSomeScript &= "Compliance_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtCustCompliance.Rows.Count - 1
                strPRowID = Trim(dtCustCompliance.Rows(iLoop).Item("pRowID"))
                strCompDescr = Replace(dtCustCompliance.Rows(iLoop).Item("CompDescr"), "'", "&#39;")
                strComplianceRowID = dtCustCompliance.Rows(iLoop).Item("ComplianceRowID")
                strSignDescr = Replace(dtCustCompliance.Rows(iLoop).Item("SignDescr"), "'", "&#39;")
                strComplianceRateID = Trim(dtCustCompliance.Rows(iLoop).Item("ComplianceRateID"))
                iSelected = Val(dtCustCompliance.Rows(iLoop).Item("IsSelected"))
                strSomeScript &= "Compliance_addItem('" & strPRowID & "','" & strCompDescr & "','" & strComplianceRowID & "','" & strSignDescr & "','" & strComplianceRateID & "'," & iSelected & ");" & vbNewLine

            Next
            '' ---------------------------------------------------------------------------------------------   

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "Compliance_SetIndex(Compliance_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_NominatedAlliances() As String

            Dim iLoop, iTurnOverYear, iSelected As Integer
            Dim strSomeScript, strAllianceID, strAllianceName, strRoles As String

            strSomeScript = "" : strAllianceID = "" : strAllianceName = "" : strRoles = ""
            iTurnOverYear = 0 : iSelected = 0
            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("NominatedAlliancesJS", "Scripts/NominatedAlliances.js")
            strSomeScript &= "NominatedAlliances_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ",'" & Replace(Trim(strAllianceRoleString), "'", "&#39;") & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtNominatedAlliances.Rows.Count - 1
                strAllianceID = Trim(dtNominatedAlliances.Rows(iLoop).Item("AllianceID"))
                strAllianceName = Replace(Trim(dtNominatedAlliances.Rows(iLoop).Item("AllianceName")), "'", "&#39;")
                strRoles = Trim(dtNominatedAlliances.Rows(iLoop).Item("Roles"))
                iSelected = Val(dtNominatedAlliances.Rows(iLoop).Item("IsSelected"))
                strSomeScript &= "NominatedAlliances_addItem('" & strAllianceID & "', '" & strAllianceName & "', '" & strRoles & "'," & iSelected & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------   
            'If iLoop = 0 Then strSomeScript &= "NominatedAlliances_addItem('', '0', '0', 1);" & vbNewLine
            'strSomeScript &= "NominatedAlliances_CheckNominatedAlliances();" & vbNewLine

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "NominatedAlliances_SetIndex(NominatedAlliances_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_Product() As String

            Dim iLoop, iSelected As Integer
            Dim strSomeScript, strPRowID, strProductID, strProductDescr, strSubCategoryID, strSubCategoryDescr, strCategoryID, strCategoryDescr As String

            strSomeScript = "" : strPRowID = "" : strProductID = "" : strProductDescr = "" : strSubCategoryID = "" : strSubCategoryDescr = ""
            strCategoryID = "" : strCategoryDescr = ""

            iSelected = 0
            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductHTC_JS", "Scripts/Product.js")
            strSomeScript &= "Product_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtProduct.Rows.Count - 1
                strPRowID = Trim(dtProduct.Rows(iLoop).Item("pRowID"))
                strProductID = Trim(dtProduct.Rows(iLoop).Item("ProductID"))
                strProductDescr = Replace(Trim(dtProduct.Rows(iLoop).Item("ProductDescr")), "'", "&#39;")
                strSubCategoryID = Trim(dtProduct.Rows(iLoop).Item("SubCategoryID"))
                strSubCategoryDescr = Replace(Trim(dtProduct.Rows(iLoop).Item("SubCategoryDescr")), "'", "&#F39;")
                strCategoryID = Trim(dtProduct.Rows(iLoop).Item("CategoryID"))
                strCategoryDescr = Replace(Trim(dtProduct.Rows(iLoop).Item("CategoryDescr")), "'", "&#39;")
                iSelected = Val(dtProduct.Rows(iLoop).Item("IsSelected"))

                strSomeScript &= "Product_addItem('" & strPRowID & "'," & _
                                                    "'" & strProductID & "'," & _
                                                    "'" & strProductDescr & "'," & _
                                                    "'" & strSubCategoryID & "'," & _
                                                    "'" & strSubCategoryDescr & "'," & _
                                                    "'" & strCategoryID & "'," & _
                                                    "'" & strCategoryDescr & "'," & _
                                                    "" & iSelected & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------   

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "Product_SetIndex(Product_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_Department() As String

            Dim iLoop, intTeamMode, intCommisionMode As Integer
            Dim strSomeScript, strTeamString, strCommisionString As String
            Dim drD() As DataRow

            strSomeScript = ""
            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("DepartmentHTC_JS", "Scripts/Department.js")
            strSomeScript &= "Department_setVars(" & intMode & "," _
                & "" & CommonFxn.User.ScreenType & "," _
                & "" & IIf(InStr("__000__110__111__", "_" & strTeamDef & "_") > 0, 1, 0) & "," _
                & "" & IIf(blnCommissionView And InStr("__000__110__111__", "_" & strCommDef & "_") > 0, 1, 0) & "," _
                & "" & dtProduct.Rows.Count & "," _
                & "" & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~91")) & "," _
                & "" & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~81")) & "," _
                & "" & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~07~03")) & "," _
                & "" & IIf(blnCommissionSetting, 1, 0) _
                & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtDept.Rows.Count - 1
                intTeamMode = 0 : strTeamString = "" : intCommisionMode = 0 : strCommisionString = ""

                '' ---------- Identify Team Mode -----------------
                intTeamMode = Val(dtDept.Rows(iLoop).Item("DeptTeamMode"))
                If intTeamMode = 1 Then
                    strTeamString = Trim(dtDept.Rows(iLoop).Item("DeptTeamName"))
                ElseIf intTeamMode = 2 Then
                    strTeamString = Trim(dtDept.Rows(iLoop).Item("DeptTeamID"))
                End If
                '' -----------------------------------------------

                '' ---------- Identify Commision Mode ------------
                intCommisionMode = Val(dtDept.Rows(iLoop).Item("DeptCommissionsMode"))
                If intCommisionMode = 1 Then
                    strCommisionString = Trim(dtDept.Rows(iLoop).Item("DeptCommissionDs"))
                ElseIf intCommisionMode = 2 Then
                    strCommisionString = Format(Val(dtDept.Rows(iLoop).Item("DeptCommissionsPage")), "0.##") _
                        & "~" & Format(Val(dtDept.Rows(iLoop).Item("DeptCommissionsLeadTime")), "0")
                End If
                '' -----------------------------------------------

                '' ---------- Add Row ----------------------------
                strSomeScript &= "Department_addItem('" & Trim(dtDept.Rows(iLoop).Item("DeptID")) & "'," _
                    & "'" & Replace(Trim(dtDept.Rows(iLoop).Item("DeptDescr")), "'", "&#39;") & "'," _
                    & "'" & Trim(dtDept.Rows(iLoop).Item("pRowID")) & "'," _
                    & "" & Val(dtDept.Rows(iLoop).Item("IsSelected")) & "," _
                    & "'" & Format(dtDept.Rows(iLoop).Item("BusinessProjection"), "0.##") & "'," _
                    & "" & intTeamMode & ",'" & Replace(Trim(strTeamString), "'", "&#39;") & "'," _
                    & "" & intCommisionMode & ",'" & Replace(Trim(strCommisionString), "'", "&#39;") & "'," _
                    & "" & Val(dtDept.Rows(iLoop).Item("Freights")) & ",'" & Trim(dtDept.Rows(iLoop).Item("OverHeads")) & "'," _
                    & "'" & Trim(dtDept.Rows(iLoop).Item("Taxes")) & "'," _
                    & "'" & Trim(dtDept.Rows(iLoop).Item("CommissionSetting")) & "'" _
                    & ");" & vbNewLine
                '' -----------------------------------------------
                ''Add Freights & OverHeads AC Brother Customization 16 Dec 14 By DK
            Next

            strSomeScript &= "ChangeFiscalYear(0);" & vbNewLine
            '' strSomeScript &= "FillDeptCombo();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------   

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "Department_SetIndex(Department_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_AssoMachineInfo() As String
            Dim iLoop As Integer
            Dim strSomeScript, sQry, sActivityList As String
            sQry = "SELECT ISNULL(MainDescr,'') As Activity, pGenRowID as ActivityID " & _
                " FROM GenMst " & _
                " WHERE GenID = '045' AND numval3=3 AND recEnable > 0 "
            dsAssoInfo = CommonFxn.GetData(sQry)
            If dsAssoInfo.Tables(0).Rows.Count < 1 Then Return ""

            sActivityList = ""
            For iLoop = 0 To dsAssoInfo.Tables(0).Rows.Count - 1
                sActivityList &= IIf(Trim(sActivityList) <> "", "|", "") & _
                     Trim(dsAssoInfo.Tables(0).Rows(iLoop).Item("Activity")) & "~" & Trim(dsAssoInfo.Tables(0).Rows(iLoop).Item("ActivityID"))
            Next

            strSomeScript = ""
            ' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("AssoMachineInfoJS", "Scripts/AssoMachineInfo.js")
            strSomeScript &= "AssoMachineInfo_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ", '" & Replace(sActivityList, "'", "&#39;") & "');" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Display Rows ---------------------------------------------------------------------
            If dtAssoMachineInfo.Rows.Count > 0 Then
                For iLoop = 0 To dtAssoMachineInfo.Rows.Count - 1
                    strSomeScript &= "AssoMachineInfo_addItem( '" & Trim(dtAssoMachineInfo.Rows(iLoop).Item("pRowID")) & "', " & _
                            " '" & CommonFxn.DateCheck.DateToString(dtAssoMachineInfo.Rows(iLoop).Item("EffectDate")) & "', " & _
                            " '" & Trim(dtAssoMachineInfo.Rows(iLoop).Item("ActivityID")) & "', " & _
                            " " & Val(dtAssoMachineInfo.Rows(iLoop).Item("AllocateQty")) & ", " & _
                            " " & Val(dtAssoMachineInfo.Rows(iLoop).Item("TotalQty")) & ");" & vbNewLine
                Next
            Else
                strSomeScript &= "AssoMachineInfo_Add();" & vbNewLine
            End If
            ' ---------------------------------------------------------------------------------------------   

            ' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "AssoMachineInfo_SetIndex(AssoMachineInfo_Heading_Rows);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.AssoEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('ASSOENTRY" & Trim(strAssociateTypeID) & "', AssoEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append(FrontObject.JSComboArrayX(dtSubTeam, "SubTeam", False, ""))
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            If dtHdr.Rows(0).Item("pRowID") <> "" Then
                '' ---- Vendor Details -------------------------------------------------           
                If InStr("__02__", strAssociateTypeID) > 1 Then
                    sbScript.Append(BuildClientSideScript_VendorDetails())
                    sbScript.Append(BuildClientSideScript_AssoMachineInfo())
                End If
                '' ----------------------------------------------------------------------

                '' ---- Associate Penalties ---------------------------------------------
                If InStr("__01__", strAssociateTypeID) > 1 Then
                    sbScript.Append(BuildClientSideScript_AssoPenalties())
                    sbScript.Append(BuildClientSideScript_Compliance())
                End If
                '' ----------------------------------------------------------------------

                '' ---- Nominated Alliances ---------------------------------------------
                sbScript.Append(BuildClientSideScript_NominatedAlliances())
                '' ----------------------------------------------------------------------

                '' ---- Division --------------------------------------------------------
                sbScript.Append("var DivisionList_Records = 0;" & vbNewLine)
                If InStr("__02__21__91__", strAssociateTypeID) <= 0 And Not IsNothing(dtDivision) Then
                    sbScript.Append("DivisionList_Records = " & dtDivision.Rows.Count & ";" & vbNewLine)
                End If
                sbScript.Append("function Division_Save() {" & vbNewLine)
                sbScript.Append("   var i;" & vbNewLine)
                sbScript.Append("   var strTeamDetail='';" & vbNewLine)
                sbScript.Append("   for(i=0;i<DivisionList_Records;i++) {" & vbNewLine)
                sbScript.Append("       strTeamDetail += ((strTeamDetail=='') ? '': '~')" & vbNewLine)
                sbScript.Append("                     + GetValueByID('hdAssoDivisionID_'+ i )" & vbNewLine)
                sbScript.Append("                     + '|' + GetValueByID('chkDivisionInclude_'+ i,'nchk' );" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
                sbScript.Append("   SetValueByID('hdDivision_Save','',strTeamDetail);" & vbNewLine)
                sbScript.Append("   return true; 	" & vbNewLine)
                sbScript.Append("}" & vbNewLine)
                '' ----------------------------------------------------------------------

                '' ---- Product ---------------------------------------------------------
                If InStr("__01__02__", strAssociateTypeID) > 1 Then
                    sbScript.Append(BuildClientSideScript_Product())
                End If
                '' ----------------------------------------------------------------------

                '' ---- Department ------------------------------------------------------
                If InStr("__01__02__", strAssociateTypeID) > 1 Then
                    sbScript.Append(BuildClientSideScript_Department())
                End If
                '' ----------------------------------------------------------------------

            End If

            '' ---- Save Data -------------------------------------------------------
            sbScript.Append("function SetICValues() {" & vbNewLine)
            sbScript.Append("   var iICFormat = 0;" & vbNewLine)

            sbScript.Append("   iICFormat = getNumeric(GetValueByID('" & cboICFormat.ClientID & "'));" & vbNewLine)

            sbScript.Append("   SetAttributeByID('tdICNumberCaption', '', 'visibility', ((iICFormat > 0) ? 'visible' : 'hidden') );" & vbNewLine)
            sbScript.Append("   SetAttributeByID('tdICNumberValue', '', 'visibility', ((iICFormat > 0) ? 'visible' : 'hidden') );" & vbNewLine)

            sbScript.Append("   SetAttributeByID('tdICSignCaption0', '', 'visibility', ((iICFormat > 0) ? 'visible' : 'hidden') );" & vbNewLine)
            sbScript.Append("   SetAttributeByID('tdICSignCaption1', '', 'visibility', ((iICFormat == 1) ? 'visible' : 'hidden') );" & vbNewLine)
            sbScript.Append("   SetAttributeByID('tdICSignValue1', '', 'visibility', ((iICFormat > 0) ? 'visible' : 'hidden') );" & vbNewLine)
            sbScript.Append("   SetAttributeByID('tdICSignCaption2', '', 'visibility', ((iICFormat == 1) ? 'visible' : 'hidden') );" & vbNewLine)
            sbScript.Append("   SetAttributeByID('tdICSignValue2', '', 'visibility', ((iICFormat == 1) ? 'visible' : 'hidden') );" & vbNewLine)

            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Call Submit -----------------------------------------------------
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   var objBtn = document.getElementById('btnUpdate');" & vbNewLine)
            sbScript.Append("   if(objBtn != null) { " & vbNewLine)
            sbScript.Append("       objBtn.click();" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Save Data -------------------------------------------------------
            sbScript.Append("function SaveData() {" & vbNewLine)
            sbScript.Append("   var iVal, sVal, oTxt, sAddressCaption = '';" & vbNewLine)

            If Trim(strAssociateTypeID) = "01" And (Trim(dtHdr.Rows(0).Item("CountryName")) = "") Then
                sbScript.Append("sAddressCaption = 'Country';" & vbNewLine)
            ElseIf Trim(strAssociateTypeID) = "02" And (Trim(dtHdr.Rows(0).Item("City")) = "" Or Trim(dtHdr.Rows(0).Item("State")) = "" Or Trim(dtHdr.Rows(0).Item("Zip")) = "" Or Trim(dtHdr.Rows(0).Item("ZoneID")) = "" Or Trim(dtHdr.Rows(0).Item("CountryName")) = "") Then
                sbScript.Append("sAddressCaption = 'Address';" & vbNewLine)
            End If

            sbScript.Append("   // ----- Validate Name ----------------------" & vbNewLine)
            sbScript.Append("   oTxt = GetObjectByID('txtName');" & vbNewLine)
            sbScript.Append("   if(oTxt != null && IsBlank(oTxt.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify " & strProfile & " Name.'); oTxt.focus(); return false; }" & vbNewLine)
            sbScript.Append("   // ------------------------------------------" & vbNewLine)

            sbScript.Append("   // ----- Approval Status --------------------" & vbNewLine)
            sbScript.Append("   iVal = GetValueByID('ChkApprove', 'nchk');" & vbNewLine)
            sbScript.Append("   SetValueByID('hdApprove', '', iVal);" & vbNewLine)

            sbScript.Append("   if(iVal > 0 && !IsBlank(sAddressCaption))" & vbNewLine)
            sbScript.Append("   { alert('' + sAddressCaption + ' is missing.\n\nCannot Approve the " & strProfile & ".'); return false; }" & vbNewLine)
            sbScript.Append("   // ------------------------------------------" & vbNewLine)

            sbScript.Append("   // ----- Prompt If Color Code Changed -------" & vbNewLine)
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0 And Trim(strpRowID) <> "" Then
                sbScript.Append("   if(GetValueByID('" & CboColorCode.ClientID & "') != GetValueByID('hdColorValue')) { " & vbNewLine)
                sbScript.Append("       sVal = GetValueByID('hdColorRemarks');" & vbNewLine)
                sbScript.Append("       sVal = window.prompt('Please Specify Reason for Alert Level (Color) Change', sVal); " & vbNewLine)
                sbScript.Append("       if (sVal == null || IsBlank(sVal)) return false;" & vbNewLine)
                sbScript.Append("       SetValueByID('hdColorRemarks', '', sVal);" & vbNewLine)
                sbScript.Append("       if(sVal.length > 100)" & vbNewLine)
                sbScript.Append("       { alert('The reason specified for Alert Level (Color) Change is of ' + sVal.length + ' characters, whereas maximum of 100 characters are permissible.'); return false; }" & vbNewLine)
                sbScript.Append("   } " & vbNewLine)
            End If
            sbScript.Append("   // ------------------------------------------" & vbNewLine)

            sbScript.Append("   // ----- Validate & Save Details ------------" & vbNewLine)
            If dtHdr.Rows(0).Item("pRowID") <> "" Then
                If blnNominatedAlliancesApplicable Then sbScript.Append("   if(NominatedAlliances_Save) { if(!NominatedAlliances_Save()) return false; } " & vbNewLine)
                sbScript.Append("   if(Savelink) { if(!Savelink()) return false; } " & vbNewLine)

                If Trim(strAssociateTypeID) = "01" Then
                    sbScript.Append("   if(Division_Save) { if(!Division_Save()) return false; } " & vbNewLine)
                    sbScript.Append("   if(AssoPenalties_Save) { if(!AssoPenalties_Save()) return false; } " & vbNewLine)
                    sbScript.Append("   if(Department_Save) { if(!Department_Save()) return false; } " & vbNewLine)
                    sbScript.Append("   if(Compliance_Save) { if(!Compliance_Save()) return false; } " & vbNewLine)
                ElseIf Trim(strAssociateTypeID) = "02" Then
                    sbScript.Append("   if(VendorDetails_Save) { if(!VendorDetails_Save()) return false; } " & vbNewLine)
                    sbScript.Append("   if(AssoMachineInfo_Save) { if(!AssoMachineInfo_Save()) return false; } " & vbNewLine)
                End If

                If Trim(strAssociateTypeID) = "01" Or Trim(strAssociateTypeID) = "02" Then '' Save UDP
                    sbScript.Append("   if(Product_Save) { if(!Product_Save()) return false; } " & vbNewLine)
                End If
                If Trim(strAssociateTypeID) = "01" Or Trim(strAssociateTypeID) = "02" Or Trim(strAssociateTypeID) = "16" Or Trim(strAssociateTypeID) = "17" Or Trim(strAssociateTypeID) = "18" Or Trim(strAssociateTypeID) = "19" Then
                    sbScript.Append("   var objFrame =  GetObjectByID('idudpframe');" & vbNewLine)
                    sbScript.Append("   var objWindow = (objFrame.contentWindow || objFrame.contentDocument);" & vbNewLine)
                    sbScript.Append("   if (objWindow.document)objWindow = objWindow.document;" & vbNewLine)

                    sbScript.Append("   var objBtn = objWindow.getElementById('btnUpdate');" & vbNewLine)

                    sbScript.Append("   if(objFrame != null && objBtn != null) { " & vbNewLine)
                    sbScript.Append("       objBtn.click();" & vbNewLine)
                    sbScript.Append("   }" & vbNewLine)
                End If
            End If
            sbScript.Append("   // ------------------------------------------" & vbNewLine)


            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then
                sbScript.Append("   if (GetParentObjectByID('Buttlookup') != null)" & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('Buttlookup', '', 'click', '');" & vbNewLine)
                sbScript.Append("   else SetParentAttributeByID('Buttgo', '', 'click', '');" & vbNewLine)
            End If

            sbScript.Append("   FillComboFromArray('cboAssoTeam', SubTeamArray, 'hdAssoTeam');" & vbNewLine)
            sbScript.Append("   CheckEmailByID('txtMail',1);" & vbNewLine)
            sbScript.Append("   CheckWebURLByID('txtUrl',1);" & vbNewLine)
            sbScript.Append("   CheckPhoneByID('txtPhone1',1);" & vbNewLine)
            sbScript.Append("   CheckPhoneByID('txtPhone2',1);" & vbNewLine)
            sbScript.Append("   CheckPhoneByID('txtPhone3',1);" & vbNewLine)
            sbScript.Append("   CheckPhoneByID('txtFax',1);" & vbNewLine)

            sbScript.Append("   SetICValues();" & vbNewLine)
            If InStr(Request.RawUrl, "#") < 1 Then sbScript.Append("   SetAttributeByID('txtName', '', 'focus', '');" & vbNewLine)
            If Not Page.IsPostBack Then sbScript.Append("   jsSetWindowPosition(800, screen.availHeight - 40, true); " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
