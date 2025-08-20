Namespace BuyerEaseBH

    Partial Class AddressDetail
        Inherits System.Web.UI.Page
#Region " Class level variables "


        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset, DS As DataSet
        Public dtAddrDtl As New DataTable

        Public strGenTypeID, strOptionID, strParam, strAssoType, strAssoID, strAssoDescr As String
        Public strpRowID, strAddrType, strNumVal, strProfile, strAddDescr, strAuditLog As String
        Public strAssociateTypeID, strQuery As String
        Public intMode, intErrorCode, intAction, intDtFormat As Integer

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

            Dim arrParam(), strHid, arrHid(), strAssoTypeQry As String

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strGenTypeID = Trim(Request("GenTypeID"))
            strOptionID = Trim(Request("OptionID"))
            strParam = Trim(Request("Param"))
            strAssoType = Trim(Request("AssoType"))
            strAssoID = Trim(Request("AssoID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("Mode"))
            strAddrType = Trim(Request("AddrType"))
            strNumVal = Trim(Request("NumVal"))
            strAssociateTypeID = Trim(Request("AssociateTypeID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            arrParam = Split(strParam, "|")
            If arrParam.Length < 2 Then ReDim Preserve arrParam(1)

            strHid = Request("hidsub")
            If strHid <> "" Then
                arrHid = Split(strHid, ",")
                If arrHid.Length < 5 Then ReDim Preserve arrHid(4)
                strGenTypeID = arrHid(0)
                strAssoID = arrHid(1)       ' AssoID
                strAssoType = arrHid(2)     ' associate type 
                strAddrType = arrHid(3)     ' Address Type of the associate type
                intMode = Val(arrHid(4))
                strpRowID = arrHid(5)
            End If

            If Trim(CommonFxn.User.ContactID) <> "" Then
                strAssoID = CommonFxn.User.ContactID
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strpRowID = CommonFxn.User.AssoContactID
            End If

            If CommonFxn.User.ContactType > 0 Then
                strAssoID = CommonFxn.User.ContactID
                strAssoType = IIf(CommonFxn.User.ContactType = 2, "02", "01")
            End If
            ' --------------------------------------------------
            strAssoTypeQry = " Select MainID, MainDescr from Sysdata22 " & _
               " Where Genid = '31' and MainID = '" & strAssociateTypeID & "' "

            Dataset = CommonFxn.GetData(strAssoTypeQry)
            If Not IsNothing(Dataset) Then
                If Dataset.Tables(0).Rows.Count > 0 Then
                    strAssoDescr = Dataset.Tables(0).Rows(0).Item("MainDescr")
                End If
            End If
            ' --------------------------------------------------

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()
            Me.Title = Replace(strProfile, "'", "&#39;") & " - " & Replace(strAddDescr, "'", "&#39;") & " Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strSql As String

            ' -- ValiDate Associate Entry Rights -----------------
            'strSql = " Select sys.SubDescr as SubDescr " & _
            '    " from Sysdata22 sys " & _
            '    " /*Inner join UserRight Usr on Usr.optionID='" & strOptionID & "' " & _
            '    "       And Usr.UserID='" & CommonFxn.User.ID & "' and Usr.ExtraParam = sys.SubID */ " & _
            '    " Where sys.GenID ='30' and sys.MainID='" & strGenTypeID & "' And sys.SubID = '" & strAssoType & "' "
            strSql = " Select sys.SubDescr as SubDescr " & _
                " from Sysdata22 sys " & _
                " /*Inner join UserRight Usr on Usr.optionID='" & strOptionID & "' " & _
                "       And Usr.UserID='" & CommonFxn.User.ID & "' and Usr.ExtraParam = sys.SubID */ " & _
                " Where sys.GenID ='31' And sys.MainID = '" & strGenTypeID & "'  And sys.SubID = '" & strAssociateTypeID & "' "
            ' Get Address Type 
            strSql = strSql & "               " & Chr(253) & "           " & _
                " Select ISNULL(ud.SubDescr,sys.SubDescr) As SubDescr, sys.numVal1 from sysdata22 sys " & _
                " Left join UserData22 ud on ud.GenID = sys.GenID And ud.MainID = sys.MainID And ud.SubID = sys.SubID " & _
                " Where sys.GenID='33' And sys.MainID ='" & strAssociateTypeID & "' And sys.SubID='" & strAddrType & "' "
            ' --------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)

            If Dataset.Tables(0).Rows.Count < 1 Then Return False

            strProfile = Dataset.Tables(0).Rows(0).Item("SubDescr")
            If Dataset.Tables(1).Rows.Count > 0 Then
                strAddDescr = Dataset.Tables(1).Rows(0).Item("SubDescr")
            End If

            ' ----------------------------------------------

            ' ---- Get Address Type Descr ------------------
            strSql = " Select h.DisplayName As AssoDescr, ISNULL(a.pRowID,'') As pRowID, " & _
                " ISNULL(a.AddrType,'') As AddrType, ISNULL(ud.SubDescr,sys.SubDescr) As AddrTypeName, " & _
                " ISNULL(a.Name,'') as Name, ISNULL(a.DisplayName,'') As DisplayName, " & _
                " ISNULL(a.Address,'') As Address, " & _
                " ISNULL(a.City,'') As City, ISNULL(a.Zip,'') As Zip, ISNULL(a.State,'') As State, " & _
                " ISNULL(a.CountryID,'') as CountryID, ISNULL(gdCountry.MainDescr,'') CountryName, " & _
                " ISNULL(a.PhoneNo1,'') As PhoneNo1, ISNULL(a.PhoneNo2,'') As PhoneNo2, " & _
                " ISNULL(a.PhoneNo3,'') As PhoneNo3, ISNULL(a.Fax,'') As Fax, " & _
                " ISNULL(a.Email,'') As Email, ISNULL(a.WebURL,'') As WebURL, " & _
                " ISNULL(a.CityCode,'') as CityCode, ISNULL(a.CountryCode,'') as CountryCode, " & _
                " ISNULL(Zone.MainDescr,'') as Zone, ISNULL(a.ZoneID,'') as ZoneID, " & _
                " ISNULL(a.chrVal1,'') as chrVal1, ISNULL(a.chrVal2,'') as chrVal2, ISNULL(a.chrVal3,'') as chrVal3, " & _
                " ISNULL(a.DefaultShipTo,0) As DefaultShipTo, ISNULL(a.ShipToSeq,0) As ShipToSeq, " & _
                " ISNULL(gdPortD.MainDescr,'') as PortofDischargeDs, ISNULL(a.PortofDischargeID,'') as PortofDischargeID, " & _
                " ISNULL(a.PaddingDays," & Val(CommonFxn.Company.Company.Item("PaddingDays")) & ") As PaddingDays, " & _
                " ISNULL(a.PortID,'') As PortID, ISNULL(a.TrasportDays,0) As TrasportDays, " & _
                " ISNULL(co.pRowID,'') As CoRowID, DateAdd(ss," & CommonFxn.User.TimeDiff & ",a.recDt) recDt, " & _
                " dateadd(ss," & CommonFxn.User.TimeDiff & ",a.recAddDt) recAddDt, ISNULL(um.UserName,'') As recUserName " & _
                " From AssoHeader h " & _
                " Left join CompanyMaster co on co.AssoID = h.pRowID " & _
                " Left Join AssoAddress a On a.AssoID=h.pRowID And a.pRowID='" & strpRowID & "' " & _
                " Left Join gdCountry gdCountry on a.CountryID = gdCountry.pGenRowID " & _
                " Left Join sysData22 sys on sys.GenID='33' and sys.MainID=a.AssoType and sys.SubID=a.AddrType " & _
                " Left join UserData22 ud on ud.GenID = sys.GenID And ud.MainID = sys.MainID And ud.SubID = sys.SubID " & _
                " Left outer join UserMaster um On um.pUserID = a.recUser " & _
                " Left join GenMst Zone on a.ZoneID = Zone.pGenRowID  and Zone.GenID = '205' " & _
                " Left Join GenMst gdPortD On gdPortD.pGenRowID = a.PortofDischargeID " & _
                " Where h.pRowID='" & strAssoID & "' and h.AssociateTypeID = '" & strAssociateTypeID & "'"
            ' ----------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            dtAddrDtl = Dataset.Tables(0)

            If Dataset.Tables(0).Rows.Count < 1 Then Return False
            'If Trim(Dataset.Tables(0).Rows(0).Item("AddrTypeName")) <> "" Then strAddDescr = Dataset.Tables(0).Rows(0).Item("AddrTypeName")

            ' If Trim(strAddDescr) = "" Then Return False
            If Trim(dtAddrDtl.Rows(0).Item("pRowID")) = "" Then
                intMode = 1
            Else
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtAddrDtl.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtAddrDtl.Rows(0).Item("recAddDt") < dtAddrDtl.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtAddrDtl.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtAddrDtl.Rows(0).Item("recUserName"))
            End If

            If intMode = 1 Then
                If strAssoType = "04" And CommonFxn.User.ContactType > 0 Then Return False ' Vendor cannot add 
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strAssociateTypeID) Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strAssociateTypeID), 2, 0)
            End If

            strQuery = " Select Count(*) from AssoAddress Where AssoID='" & strAssoID & "'"
            DS = CommonFxn.GetData(strQuery)
            If DS.Tables(0).Rows(0).Item(0) < 1 Then
                strAddDescr = "Main Office"
                strAddrType = "01"
            End If

            btnUpdate.Visible = intMode > 0

            Return True
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim Qry, strUserID As String

            strUserID = CommonFxn.User.ID

            ' -- Get Form Values to Datatables ---------------------------
            If GetFormValuesToDataTables() Then Exit Sub
            ' ------------------------------------------------------------

            ' == Save Header Information ==============================================================================

            ' -- Server side Validations ---------------------------------
            Qry = " Select DisplayName from AssoAddress" & _
               " Where AssoID='" & strAssoID & "' " & _
               "       And pRowID <> '" & strpRowID & "' and AssoMainID = '" & strAssociateTypeID & "' " & _
               "       And DisplayName='" & Replace(dtAddrDtl.Rows(0).Item("DisplayName"), "'", "''") & "'"
            Dataset = CommonFxn.GetData(Qry)

            If Dataset.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Display Name already exists for " & Dataset.Tables(0).Rows(0).Item("DisplayName") & " !")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Save DataTable to Database ------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Save Header Information --------------------------------
            If Trim(strpRowID) = "" Then
                strpRowID = CommonFxn.GenerateNewID("AssoAddress")

                'Inserting the Data
                Qry = "Insert into AssoAddress ( pRowID, LocID, AssoID, AssoType, AssoMainID, AddrType, " & _
                    " Name, DisplayName, Address, City, Zip, State, CountryID, " & _
                    " PhoneNo1, PhoneNo2, PhoneNo3, Fax, Email, WebURL, " & _
                    " CountryCode, CityCode, ZoneID, chrVal1, chrVal2, chrVal3, DefaultShipTo, ShipToSeq, PortofDischargeID, " & _
                    " PortID, PaddingDays, TrasportDays, recDirty, recEnable, recUser) " & _
                    " Values ('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strAssoID & "', '" & strAssoType & "', '" & strAssociateTypeID & "', '" & strAddrType & "', " & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("Name"), "'", "''") & "'," & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("DisplayName"), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtAddrDtl.Rows(0).Item("Address")), "'", "''") & "', " & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("City"), "'", "''") & "', " & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("Zip"), "'", "''") & "'," & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("State"), "'", "''") & "'," & _
                    " " & IIf(Trim(dtAddrDtl.Rows(0).Item("CountryID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("CountryID") & "'")) & ", " & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo1"), "'", "''") & "', " & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo2"), "'", "''") & "'," & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo3"), "'", "''") & "', " & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("Fax"), "'", "''") & "'," & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("Email"), "'", "''") & "', " & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("WebURL"), "'", "''") & "'," & _
                    " '" & Trim(dtAddrDtl.Rows(0).Item("CountryCode")) & "', " & _
                    " '" & Trim(dtAddrDtl.Rows(0).Item("CityCode")) & "', " & _
                    " " & IIf(Trim(dtAddrDtl.Rows(0).Item("ZoneID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("ZoneID")) & "'") & ", " & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("chrVal1"), "'", "''") & "', " & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("chrVal2"), "'", "''") & "', " & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("chrVal3"), "'", "''") & "', " & _
                    " " & Val(dtAddrDtl.Rows(0).Item("DefaultShipTo")) & ", " & _
                    " " & Val(dtAddrDtl.Rows(0).Item("ShipToSeq")) & ", " & _
                    " " & IIf(Trim(dtAddrDtl.Rows(0).Item("PortofDischargeID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("PortofDischargeID")) & "'") & ", " & _
                    " '" & Replace(dtAddrDtl.Rows(0).Item("PortID"), "'", "''") & "', " & _
                    " " & Val(dtAddrDtl.Rows(0).Item("PaddingDays")) & ", " & _
                    " " & Val(dtAddrDtl.Rows(0).Item("TrasportDays")) & ", " & _
                    " 1, 1, '" & CommonFxn.User.ID & "' ) "
                If CommonFxn.ExecuteQuery(Qry, strpRowID, "Insertion of Address information", strProfile & "Profile") < 0 Then
                    strpRowID = ""
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not insert the header record!")
                    Exit Sub
                End If
            Else
                Qry = " Update AssoAddress set Name = '" & Replace(dtAddrDtl.Rows(0).Item("Name"), "'", "''") & "'," & _
                    " DisplayName = '" & Replace(dtAddrDtl.Rows(0).Item("DisplayName"), "'", "''") & "', " & _
                    " Address = '" & Replace(dtAddrDtl.Rows(0).Item("Address"), "'", "''") & "', " & _
                    " City = '" & Replace(dtAddrDtl.Rows(0).Item("City"), "'", "''") & "', " & _
                    " Zip = '" & Replace(dtAddrDtl.Rows(0).Item("Zip"), "'", "''") & "'," & _
                    " State = '" & Replace(dtAddrDtl.Rows(0).Item("State"), "'", "''") & "'," & _
                    " CountryID = " & IIf(dtAddrDtl.Rows(0).Item("CountryID") = "", "Null", "'" & dtAddrDtl.Rows(0).Item("CountryID") & "'") & ", " & _
                    " PhoneNo1 = '" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo1"), "'", "''") & "', " & _
                    " PhoneNo2 = '" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo2"), "'", "''") & "'," & _
                    " PhoneNo3 = '" & Replace(dtAddrDtl.Rows(0).Item("PhoneNo3"), "'", "''") & "', " & _
                    " Fax = '" & Replace(dtAddrDtl.Rows(0).Item("Fax"), "'", "''") & "'," & _
                    " Email = '" & Replace(dtAddrDtl.Rows(0).Item("Email"), "'", "''") & "', " & _
                    " WebURL = '" & Replace(dtAddrDtl.Rows(0).Item("WebURL"), "'", "''") & "'," & _
                    " CountryCode = '" & Trim(dtAddrDtl.Rows(0).Item("CountryCode")) & "', " & _
                    " CityCode = '" & Trim(dtAddrDtl.Rows(0).Item("CityCode")) & "', " & _
                    " ZoneID = " & IIf(Trim(dtAddrDtl.Rows(0).Item("ZoneID")) = "", "Null", "'" & Trim(dtAddrDtl.Rows(0).Item("ZoneID") & "'")) & ", " & _
                    " chrVal1 = '" & Replace(dtAddrDtl.Rows(0).Item("chrVal1"), "'", "''") & "', " & _
                    " chrVal2 = '" & Replace(dtAddrDtl.Rows(0).Item("chrVal2"), "'", "''") & "', " & _
                    " chrVal3 = '" & Replace(dtAddrDtl.Rows(0).Item("chrVal3"), "'", "''") & "', " & _
                    " DefaultShipTo = " & Val(dtAddrDtl.Rows(0).Item("DefaultShipTo")) & ", " & _
                    " ShipToSeq = " & Val(dtAddrDtl.Rows(0).Item("ShipToSeq")) & ", " & _
                    " PortofDischargeID = " & IIf(dtAddrDtl.Rows(0).Item("PortofDischargeID") = "", "Null", "'" & dtAddrDtl.Rows(0).Item("PortofDischargeID") & "'") & ", " & _
                    " PortID= '" & Replace(dtAddrDtl.Rows(0).Item("PortID"), "'", "''") & "', " & _
                    " PaddingDays = " & Val(dtAddrDtl.Rows(0).Item("PaddingDays")) & ", " & _
                    " TrasportDays = " & Val(dtAddrDtl.Rows(0).Item("TrasportDays")) & ", " & _
                    " recDirty=1, recDt=getdate(), recUser='" & strUserID & "' " & _
                    " Where pRowID='" & strpRowID & "' And AssoID='" & strAssoID & "' "
                If CommonFxn.ExecuteQuery(Qry, strpRowID, "Updation of Address information", strProfile & "Profile") < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update the header record!")
                    Exit Sub
                End If
            End If

            ' ------- Update Company Details -------------------------------------
            If Val(strAssoType) = 91 Then CommonFxn.Company.UpdateCompanyDetails()
            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ' ===========================================================================================================

            intAction = 30
            ErrorCode2Msg("")
        End Sub
        Private Function GetFormValuesToDataTables() As Boolean
            Dim arrCountryID() As String
            Dim blnAddrDirty As Boolean
            '-------------------------------------------------------------
            arrCountryID = Split(Trim(Request("hdID")), "|")
            '-------------------------------------------------------------

            ' -- Get Header Information ----------------------------------
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Name", Trim(Request("txtName")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "DisplayName", Trim(Request("txtDispName")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Address", Trim(Request("txtAddress")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "City", Trim(Request("txtCity")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Zip", Trim(Request("txtZip")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "State", Trim(Request("txtState")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "CityCode", Trim(Request("txtCityCode")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "CountryCode", Trim(Request("txtCCode")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "CountryID", Trim(arrCountryID(0)), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "CountryName", Trim(Request("hdText")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "PhoneNo1", Trim(Request("txtPhone1")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "PhoneNo2", Trim(Request("txtPhone2")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "PhoneNo3", Trim(Request("txtPhone3")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Email", Trim(Request("txtMail")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Fax", Trim(Request("txtFax")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Weburl", Trim(Request("txtUrl")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "Zone", Trim(Request("hdZone")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "ZoneID", Trim(Request("hdZoneID")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "chrVal1", Trim(Request("txtchrVal1")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "chrVal2", Trim(Request("txtchrVal2")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "chrVal3", Trim(Request("txtchrVal3")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "DefaultShipTo", Val(Request("chkDefaultShipTo")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "ShipToSeq", Val(Request("txtShipToSeq")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "PortofDischargeID", Trim(Request("hdPortofDischargeID")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "PortofDischargeDs", Trim(Request("hdPortofDischargeDs")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "PortID", Trim(Request("txtPortID")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "PaddingDays", Val(Request("txtPaddingDays")), blnAddrDirty)
            blnAddrDirty = FrontObject.SetValueToDataRow(dtAddrDtl.Rows(0), "TrasportDays", Val(Request("txtTrasportDays")), blnAddrDirty)
            GetFormValuesToDataTables = Not blnAddrDirty
            ' --------------------------------------------------------------------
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

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('ADDRESSDETAIL', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
