Namespace BuyerEaseBH

    Partial Class SREDIEntryAdvance
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public EDIFxn As EDIImport
        Public DataSet, Dstemp As DataSet
        Public dtEDIHdr, dtSRHdr, dtSRImages As DataTable
        Public strOptionID, strpRowID, strAuditLog, strQry, strShipTermDays, strAutoMap As String
        Public intMode, intCloseMe, intRefresh As Integer
        Public blnProcess, blnProcessTeam, blnMap As Boolean

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        End Sub

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            InitializeComponent()
        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(SREDIEntryAdvance))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            EDIFxn = New EDIImport(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            btnUpdate.Attributes.Add("onclick", "return callSubmit(0)")
            btnProcess.Attributes.Add("onclick", "return callSubmit(0)")
            Me.Title = "EDI Sample Request"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            ' ======== Load Header ==========================================================================
            strQry = " SELECT d0.pRowID, d0.EDIFileID, d0.IsMapped, d0.NewSR, ISNULL(d0.SampleRequestID,'') As SampleRequestID, ISNULL(d0.NewSampleRequestID,'') As NewSampleRequestID, " & _
                " ISNULL(d0.CustomerID,'') As CustomerID, ISNULL(cust.DisplayName,'') as MasterCustomerName, ISNULL(d0.ClientName, '') As ClientName, " & _
                " ISNULL(d0.VendorID,'') As VendorID, ISNULL(vend.DisplayName,'') as MasterVendorName, ISNULL(d0.VendorName, '') As VendorName, " & _
                " ISNULL(d0.MRID,'') AS MRID, ISNULL(um.UserName,'') as MasterMRName, ISNULL(d0.MRName, '') As MRName, " & _
                " ISNULL(d0.SRItemID,'') AS SRItemID, ISNULL(itm.IntroCode,'') as MasterItemCode, ISNULL(d0.ClientItemCode, '') As ClientItemCode, " & _
                " ISNULL(d0.ProductCategoryID,'') AS ProductCategoryID, ISNULL(gPCat.MainDescr,'') as MasterProductCategory, ISNULL(d0.ProductCategory, '') As ProductCategory, " & _
                " ISNULL(d0.ProductID,'') AS ProductID, ISNULL(gProd.MainDescr,'') as MasterProduct, ISNULL(d0.Product, '') As Product, ISNULL(gProd.ChrVal3, '') AS ProductSubCategoryID, " & _
                " d0.[Description], d0.MasterDescription, d0.MasterComments, d0.Comments, d0.Price, d0.MasterPrice, " & _
                " d0.RequestDt, ISNULL(d0.MasterRequestDt, d0.RequestDt) As MasterRequestDt, " & _
                " d0.ReceivedDt, ISNULL(d0.MasterReceivedDt, d0.ReceivedDt) As MasterReceivedDt, " & _
                " d0.VendorDt, ISNULL(d0.MasterVendorDt, d0.VendorDt) As MasterVendorDt, " & _
                " ISNULL(d0.ProductPictureMultiple, '') As ProductPictureMultiple, ISNULL(d0.ProductPictureMultipleAction,'') As ProductPictureMultipleAction, pl.EDIType, sys.MainDescr as EDITypeDs, " & _
                " ISNULL(fl.EDIProfileID,'') As EDIProfileID, pl.ProfileName, fl.pRowID as FileLogID, ISNull(fl.EDIFileName,'') As EDIFileName, " & _
                " fl.ImportDt, fl.EDIFileCreationDate, fl.EDIFileModificationDate, fl.EDIFileSize, fl.EDIFileExtn, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(fl.EDIFileExtn)),'') As FileIcon, " & _
                " d0.recSkipDt, d0.recProcessDt, d0.recAddDt, d0.recUser, d0.recDt, ISNULL(um.UserName,'') As recUserName, " & _
                " d0.MappingString, (Select Count(*) From SubTeamDtl sd Where sd.SubTeamHdrID = d0.MRID And sd.UserID = '" & CommonFxn.User.ID & "') as IsMyTeam " & _
                " " & _
                " FROM EDIImportFileDataSR0 d0 " & _
                " INNER JOIN EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
                " INNER JOIN EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
                " INNER JOIN sysData22 sys on sys.GenID = '61' And sys.MainID = pl.EDIType " & _
                " LEFT JOIN AssoHeader Cust On Cust.pRowID = d0.CustomerID " & _
                " LEFT JOIN AssoHeader Vend On Vend.pRowID = d0.VendorID " & _
                " LEFT JOIN SubTeamHeader umMR On umMR.pRowID = d0.MRID " & _
                " LEFT JOIN UserMaster um on um.pUserID = d0.recUser " & _
                " LEFT OUTER JOIN GenMst gProd On gProd.pGenRowID = d0.ProductID And gProd.GenID ='035' " & _
                " LEFT OUTER JOIN GenMst gPCat On gPCat.pGenRowID = d0.ProductCategoryID And gPCat.GenID ='015' " & _
                " LEFT JOIN ItemMst itm On itm.pRowID = d0.SRItemID " & _
                " WHERE d0.pRowID = '" & strpRowID & "' "

            DataSet = CommonFxn.GetData(strQry)
            dtEDIHdr = DataSet.Tables(0)
            If dtEDIHdr.Rows.Count < 1 Then Return False

            If Trim(dtEDIHdr.Rows(0).Item("ProductSubCategoryID")) = "" Then
                dtEDIHdr.Rows(0).Item("ProductSubCategoryID") = GetSubCategory(dtEDIHdr.Rows(0).Item("ProductCategoryID"), dtEDIHdr.Rows(0).Item("MasterProductCategory"))
            End If
            ' ===============================================================================================

            ' ======== Load Addiional Data ==================================================================
            ' -- Load Existing SR Details ---------------------------------------------
            strQry = " Select SmplR.pRowID, SmplR.Status, SmplR.Remarks, " & _
                " ISNULL(SmplR.MRTeam,'') as MRTeam, ISNULL(umMR.UserName,'') as MR, " & _
                " ISNULL(SmplR.VendorID, '') As VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " SmplR.ItemID, ItemMst.ItemNo, ItemMst.IntroBy, ItemMst.IntroCode, 0 as ItemDirty, " & _
                " ISNULL(ItemMst.ProdID,'') As ProductID, ISNULL(gdProd.MainDescr,'') As Product, " & _
                " ISNULL(gdProd.ChrVal3, '') As SubCatgID, ISNULL(GenSC.MainDescr,'') As SubCatgDescr, " & _
                " ISNULL(GenSC.ChrVal1,'') As CatgID, ISNULL(GenC.MainDescr,'') As CatgDescr, " & _
                " SmplR.ItemDescr, SmplR.CustomerID, ISNULL(SmplR.CustDeptID,'') As CustDeptID, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, " & _
                " SmplR.RecvdDt, SmplR.RqstDT, SmplR.ReqdDt, SmplR.VendorTargetDt, SmplR.TnADays, SmplR.TnAEndDt, " & _
                " ISNULL(ItemMst.ItemBriefDescr,'') As ItemBriefDescr, " & _
                " SmplR.SampleStatusDescr, SmplR.SmplDescr, ISNULL(SmplR.SmplCost,'') As SmplCost, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName, " & _
                " SRComment = (SELECT TOP 1 CommentHTML FROM Comment WHERE ContextType = '61' AND ContextID = SmplR.pRowID ORDER By pRowID Desc) " & _
                " " & _
                " From SampleRqstHdr SmplR " & _
                " INNER JOIN ItemMst ItemMst On ItemMst.pRowID = SmplR.ItemID " & _
                " LEFT JOIN SubTeamHeader umMR on umMR.pRowID = SmplR.MRTeam " & _
                " LEFT JOIN AssoHeader Cust On Cust.pRowID = SmplR.CustomerID " & _
                " LEFT JOIN AssoHeader Ven On Ven.pRowID = SmplR.VendorID " & _
                " LEFT JOIN TeamHdr Team On Team.pRowID = SmplR.TeamID " & _
                " LEFT JOIN UserMaster COUM On COUM.pUserID= Team.CoUserID " & _
                " LEFT JOIN AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
                "            And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SmplR.CustDeptID " & _
                " LEFT JOIN GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " LEFT JOIN GenMst gdProd On gdProd.pGenRowID = ItemMst.ProdID " & _
                " Left join GenMst GenSC On GenSC.pGenRowID = gdProd.ChrVal3 And GenSC.GenID ='020' " & _
                " Left join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID ='015' " & _
                " LEFT JOIN GenMst GenSeason On GenSeason.pGenRowID = SmplR.SeasonID " & _
                " LEFT JOIN GenMst GenColor On GenColor.pGenRowID = SmplR.ColorID " & _
                " LEFT JOIN GenMst GenCancel On GenCancel.pGenRowID = SmplR.SRCancelReasonID " & _
                " LEFT JOIN UserMaster um On um.pUserID = SmplR.recUser " & _
                " LEFT JOIN UserMaster Addum On Addum.pUserID = SmplR.recAddUser " & _
                " LEFT JOIN TnAMasterRoute TnA On TnA.pRowID = ItemMst.TnAID " & _
                " LEFT JOIN GenMst GenTheme On GenTheme.pGenRowID = SmplR.ThemeID " & _
                " LEFT JOIN GenMst GenSizeGroup on GenSizeGroup.pGenRowID = ItemMst.SizeGroupID AND GenSizeGroup.GenID = '025' " & _
                " WHERE SmplR.pRowID = '" & dtEDIHdr.Rows(0).Item("SampleRequestID") & "' "

            strQry &= "          " & Chr(253) & "            " & _
              " Select pRowID, Title, ImageName, ImageExtn, 1 as IncludeFlag, 0 As recDirty " & _
              " From SampleRqstImage " & _
              " Where SRID = '" & strpRowID & "' Order by pRowID "

            ' -------------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtSRHdr = DataSet.Tables(0)
            dtSRImages = DataSet.Tables(1)

            ' ===============================================================================================

            '----- Load User Rights ---------------------------------------------------
            blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
            blnProcessTeam = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
            blnMap = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            ' -------------------------------------------------------------------------

            '----- Audit Log ----------------------------------------------------------
            strAuditLog = "Created on " & Format(dtEDIHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            If dtEDIHdr.Rows(0).Item("recAddDt") < dtEDIHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtEDIHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            End If
            strAuditLog &= " by " & Trim(dtEDIHdr.Rows(0).Item("recUserName"))
            ' -------------------------------------------------------------------------

            '----- Team Combo ---------------------------------------------------------
            ' MR
            FrontObject.FillDropDown(cboMR, LoadMR(dtEDIHdr.Rows(0).Item("CustomerID"), "", dtEDIHdr.Rows(0).Item("MRID")))
            FrontObject.FindDropDown(cboMR, dtEDIHdr.Rows(0).Item("MRID"))
            '------------------------------------------------------------------

            ' ------------------- Set Mode --------------------------------------------
            intMode = 0 : If blnMap AndAlso IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) AndAlso IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then intMode = 2

            cboMR.Visible = intMode > 0 : cboMR.Enabled = cboMR.Items.Count > 1

            btnUpdate.Visible = intMode > 0
            btnProcess.Visible = (blnProcess OrElse blnProcessTeam) AndAlso dtEDIHdr.Rows(0).Item("IsMapped") = 1 _
                    AndAlso IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) AndAlso IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt"))
            btnProcess.Value = IIf(Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "" OrElse dtEDIHdr.Rows(0).Item("NewSR") = 1, "Insert", "Update") & " Sample Request"
            ' -------------------------------------------------------------------------
            Return True
        End Function

#Region " Fill Combo "
        Private Function LoadMR(ByVal strCustomerID As String, ByVal strDeptID As String, ByVal strMRID As String) As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strQry = " SELECT sh.pRowID As recID, sh.UserName As recDs " & _
                " From SubTeamHeader sh " & _
                " Where sh.UserType = '01'  "
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~07~01")) < 1 Then
                strQry &= "And sh.pRowID IN " & _
                    "           ( SELECT ta.SubTeamID From TeamAssociate ta " & _
                    "                       Where ta.SubTeamID = sh.pRowID And ta.AssoID = '" & Trim(strCustomerID) & "' "
                If Trim(strDeptID) <> "" Then strQry &= "   And ta.DeptID = '" & Trim(strDeptID) & "' "
                strQry &= "     ) "
            End If

            If Trim(strMRID) <> "" Then
                strQry &= "          UNION        " & _
                    " SELECT sh.pRowID As recID, sh.UserName As recDs " & _
                    " FROM SubTeamHeader sh " & _
                    " WHERE sh.pRowID = '" & Trim(strMRID) & "'  "
            End If

            strQry &= " ORDER BY recDs "
            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetComboValue(ByVal strParam1 As String, ByVal strParam2 As String, ByVal strParam3 As String) As String
            Dim strReturnString As String
            Dim i As Integer
            Dim dt As DataTable

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            dt = LoadMR(strParam1, strParam2, strParam3)
            If dt.Rows.Count < 1 Then Return ""

            strReturnString = ""
            For i = 0 To dt.Rows.Count - 1
                strReturnString &= IIf(Trim(strReturnString) <> "", "|", "") _
                    & Trim(dt.Rows(i).Item("recDs")) & "~" & Trim(dt.Rows(i).Item("recID"))
            Next
            Return strReturnString
        End Function
#End Region

#Region " Save Details Via Ajax "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveAssoDtl(ByVal strName As String, ByVal strAssociateTypeID As String) As String
            Dim strAssoHdrID As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")

            ' Unique
            strQry = " Select pRowID From AssoHeader " & _
                " Where AssociateTypeID = '" & strAssociateTypeID & "' " & _
                " And ( dbo.GetFuzzyDescr(DisplayName) = dbo.GetFuzzyDescr('" & Replace(Trim(strName), "'", "''") & "') " & _
                "       Or dbo.GetFuzzyDescr(Name) = dbo.GetFuzzyDescr('" & Replace(Trim(strName), "'", "''") & "' ) " & _
                "       Or dbo.GetFuzzyDescr(Abbrv) = dbo.GetFuzzyDescr('" & Replace(Trim(strName), "'", "''") & "' ) )"

            DataSet = CommonFxn.GetData(strQry)

            If DataSet.Tables(0).Rows.Count > 0 Then Return "Name is already defined|"

            strAssoHdrID = CommonFxn.GenerateNewID("AssoHeader")
            'Inserting the Data
            strQry = "INSERT INTO AssoHeader ( pRowID, LocID, AssociateTypeID, AssoType, Name, DisplayName, Abbrv, recDirty, recEnable, recUser) " & _
                " Values ( '" & strAssoHdrID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strAssociateTypeID & "', " & _
                " " & " '" & strAssociateTypeID & "', '" & Replace(Trim(strName), "'", "''") & "', '" & Replace(Trim(strName), "'", "''") & "', " & _
                " '" & Replace(Trim(strName), "'", "''") & "',1, 1, '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(strQry, strAssoHdrID, "Insertion", "Associate Header") < 0 Then
                Return "Could not insert the record in AssoHeader Table|"
            End If

            Return "|" & strAssoHdrID
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveCategory(ByVal strName As String) As String
            If Trim(strName) = "" Then Return ""
            Dim strLocID, strpGenRowID, strSubCatgID, sError As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            strLocID = CommonFxn.ApplicationValues.Item("Location")
            strpGenRowID = "" : strSubCatgID = ""

            sError = SaveGenMst("015", strName, strpGenRowID, "", "")
            If Trim(sError) <> "" OrElse Trim(strpGenRowID) = "" Then Return sError & "||"

            sError = SaveGenMst("020", strName, strSubCatgID, strpGenRowID, "")
            If Trim(sError) <> "" Then Return sError & "||"

            Return "|" & strpGenRowID & "|" & strSubCatgID
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveProduct(ByVal strName As String, ByVal strSubCatgID As String) As String
            If Trim(strName) = "" OrElse Trim(strSubCatgID) = "" Then Return ""
            Dim strpGenRowID, sError As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            strpGenRowID = ""
            sError = SaveGenMst("035", strName, strpGenRowID, "", strSubCatgID)
            If Trim(sError) <> "" Then Return sError & "|"

            Return "|" & strpGenRowID
        End Function

        Public Function SaveGenMst(ByVal strGenID As String, ByVal strName As String, ByRef strpGenRowID As String, Optional ByVal strChrVal1 As String = "", Optional ByVal strChrVal3 As String = "") As String
            Dim strLocID, strMainID As String
            If Trim(strGenID) = "" OrElse Trim(strName) = "" Then Return ""
            strLocID = CommonFxn.ApplicationValues.Item("Location")
            strpGenRowID = ""

            ' Unique
            strQry = " SELECT pGenRowID FROM GenMst " & _
                " WHERE GenID = '" & strGenID & "' " & _
                " And ( dbo.GetFuzzyDescr(MainDescr) = dbo.GetFuzzyDescr('" & Replace(Trim(strName), "'", "''") & "') " & _
                "       Or dbo.GetFuzzyDescr(Abbrv) = dbo.GetFuzzyDescr('" & Replace(Trim(strName), "'", "''") & "' ) )"
            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables(0).Rows.Count > 0 Then Return "Name is already defined"

            'Generate the Primary Key
            strpGenRowID = CommonFxn.GenerateNewID("GenMst", "pGenRowID")


            'Generate the Candidate Key
            strQry = "SELECT ISNULL(Max(MainID),0) as MainID from GenMst where GenID = '" & strGenID & "' and LocID = '" & strLocID & "' "
            DataSet = CommonFxn.GetData(strQry)
            strMainID = strLocID & Format(Val(Mid(DataSet.Tables(0).Rows(0).Item("MainID"), 4)) + 1, "0000000")

            strQry = " INSERT INTO GENMST(pGenRowID, LocID, GenID, MainID, Abbrv, MainDescr, chrVal1, chrVal3, recEnable, recDirty, recUser ) " & _
                " Values ( '" & strpGenRowID & "', " & _
                " '" & strLocID & "', '" & strGenID & "', '" & strMainID & "', '" & Replace(strName, "'", "''") & "', '" & Replace(strName, "'", "''") & "', " & _
                " '" & Replace(strChrVal1, "'", "''") & "', '" & Replace(strChrVal3, "'", "''") & "', 1, 1, '" & CommonFxn.User.ID & "' )"
            If CommonFxn.ExecuteQuery(strQry, strGenID & "|" & strpGenRowID, "Insertion", "General Master") < 0 Then
                strpGenRowID = "" : Return "Could not insert the record in Master Table"
            End If
            Return ""
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetSubCategory(ByVal strCatgID As String, ByVal strCatgName As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            Dim strSubCatgID = ""
            strQry = " Select pGenRowID From GenMst " & _
                " Where GenID = '020' " & _
                " And ( dbo.GetFuzzyDescr(MainDescr) = dbo.GetFuzzyDescr('" & Replace(Trim(strCatgName), "'", "''") & "') " & _
                "       Or dbo.GetFuzzyDescr(Abbrv) = dbo.GetFuzzyDescr('" & Replace(Trim(strCatgName), "'", "''") & "' ) )"
            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables(0).Rows.Count > 0 Then Return DataSet.Tables(0).Rows(0).Item("pGenRowID")

            strSubCatgID = FrontObject.RetrieveInfo("GenMst", "chrVal1 = '" & strCatgID & "'", "pGenRowID", True, "pGenRowID desc")

            Return strSubCatgID
        End Function
#End Region
#End Region

#Region " Display Images "
        Public Sub DisplayImages()
            Dim iRow, iCol, iNoOfRow, iNoOfCol, intLoop As Integer
            Dim strRowID, strImgList(), strImgInsertDtl() As String
            Dim blnShowSRImage, blnShowEDIImage As Boolean

            blnShowEDIImage = True
            blnShowSRImage = Not IsNothing(dtSRHdr) AndAlso dtSRHdr.Rows.Count > 0 AndAlso Not IsNothing(dtSRImages) AndAlso dtSRImages.Rows.Count > 0

            ReDim strImgList(-1)
            ReDim strImgInsertDtl(-1)

            If Not String.IsNullOrEmpty(Trim(dtEDIHdr.Rows(0).Item("ProductPictureMultiple"))) Then
                strImgList = Trim(dtEDIHdr.Rows(0).Item("ProductPictureMultiple")).Split("|")
                strImgInsertDtl = Trim(dtEDIHdr.Rows(0).Item("ProductPictureMultipleAction")).Split("|")
            End If

            If strImgInsertDtl.Length < strImgList.Length Then ReDim Preserve strImgInsertDtl(strImgList.Length)
            If strImgList.Length < 1 Then blnShowEDIImage = False

            If Not blnShowEDIImage AndAlso Not blnShowSRImage Then Return

            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='" & IIf(blnShowSRImage, "50%", "100%") & "' align='center' valign='top' class='silver questext2 SmallCaps Bold BorderLeft BorderTop BorderRight BorderBottom'>EDI Images</td>")
            If blnShowSRImage Then
                Response.Write("<td width='49%' align='center' valign='top' class='silver questext2 SmallCaps Bold BorderLeft BorderTop BorderRight BorderBottom'>SR Images</td>")
            End If
            Response.Write("</tr>")

            Response.Write("<tr>")
            ' ================= List of EDI Images ======================================================
            Response.Write("<td width='" & IIf(blnShowSRImage, "50%", "100%") & "' align='center' valign='top' class='BorderLeft BorderTop BorderRight BorderBottom'>")
            Response.Write("<div>")


            iNoOfCol = 2 : intLoop = 0 : iNoOfRow = 0
            If strImgList.Length > 0 Then iNoOfRow = strImgList.Length / iNoOfCol
            If iNoOfRow = 0 OrElse (iNoOfRow * iNoOfCol) < strImgList.Length Then iNoOfRow += 1
            Response.Write("<table width='100%' cellspacing='0' cellpadding='0' width='100%' border='0' borderColor='silver'>")
            While iRow < iNoOfRow
                iCol = 0 : Response.Write("<tr>")
                Do While iCol < iNoOfCol
                    Response.Write("<td nowrap align='center' valign='top' class='BorderRightSilver'>")
                    If strImgList.Length > 0 AndAlso intLoop < strImgList.Length Then
                        strRowID = Trim(strImgList(intLoop))
                        Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")

                        Response.Write("<tr>")
                        '-- Set Radio Button ----------------------------------------------
                        Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderTopSilver'>")
                        Response.Write(FrontObject.BuildHTMLRadioList("Insert~0|Skip~1", "EDIImgInsertDtl_" & intLoop, Val(strImgInsertDtl(intLoop)), intMode > 0))
                        Response.Write("</td>")
                        Response.Write("<td nowrap width='99%' align='left' valign='top' class='BorderTopSilver'>&nbsp;</td>")
                        ' -----------------------------------------------------------------
                        Response.Write("</tr>")

                        '--- Show Image ---------------------------------------------------
                        Response.Write("<tr>")
                        Response.Write("<td width='100%' colspan='2' align='center' valign='top' class='BorderTopSilver' width='100%'>")
                        Response.Write(" <img id='ImgDigitalImage_ImgName_" & intLoop & "' name='ImgDigitalImage_ImgName_" & intLoop & "' alt='' " & _
                                       " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDIImportImages/" & strRowID & "' " & _
                                       " style='margin-top: 2px; cursor: pointer' border='0' />")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        ' -----------------------------------------------------------------

                        Response.Write("</table>")
                    Else : Response.Write("&nbsp;")
                    End If

                    Response.Write("</td>")
                    intLoop += 1 : iCol += 1
                Loop
                Response.Write("</tr>") : iRow += 1
            End While
            Response.Write("<input type='hidden' name='hdImgEDIImage_Length' id='hdImgEDIImage_Length' value='" & Val(strImgList.Length) & "' />")
            Response.Write("<input type='hidden' name='hdSaveEDIImage' id='hdSaveEDIImage' value='' />")
            Response.Write("</table>")

            Response.Write("</div>")
            Response.Write("</td>")
            ' =============END List of EDI Images =======================================================

            ' ================= List of SR Images =======================================================
            If blnShowSRImage Then
                Response.Write("<td width='50%' valign='top' align='center' class='BorderLeft BorderTop BorderRight BorderBottom'>")
                Response.Write("<div>")

                iNoOfCol = 2 : intLoop = 0 : iNoOfRow = 0
                If dtSRImages.Rows.Count > 0 Then iNoOfRow = dtSRImages.Rows.Count / iNoOfCol
                If iNoOfRow = 0 OrElse (iNoOfRow * iNoOfCol) < dtSRImages.Rows.Count Then iNoOfRow += 1
                Response.Write("<table width='100%' cellspacing='0' cellpadding='0' width='100%' border='0' borderColor='silver'>")
                While iRow < iNoOfRow
                    iCol = 0 : Response.Write("<tr>")
                    Do While iCol < iNoOfCol
                        Response.Write("<td nowrap align='center' valign='top' class='BorderRightSilver BorderTopSilver'>")
                        If dtSRImages.Rows.Count > 0 AndAlso intLoop < dtSRImages.Rows.Count Then
                            strRowID = Trim(dtSRHdr.Rows(intLoop).Item("pRowID"))
                            Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")

                            Response.Write("<tr>")
                            ' -----------------------------------------------------------------
                            Response.Write("<td nowrap colspan='2' width='100%' align='center' valign='top' class='BorderTopSilver'>")
                            Response.Write(Trim(dtSRHdr.Rows(intLoop).Item("Title")))
                            Response.Write("</td>")
                            ' -----------------------------------------------------------------
                            Response.Write("</tr>")

                            '--- Show Image ---------------------------------------------------
                            Response.Write("<tr>")
                            Response.Write("<td width='100%' colspan='2' align='center' valign='top' class='BorderTopSilver' width='100%'>")
                            Response.Write(" <img id='ImgDigitalImage_ImgName_" & intLoop & "' name='ImgDigitalImage_ImgName_" & intLoop & "' alt='' " & _
                                           " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDIImportImages/" & Trim(dtSRHdr.Rows(intLoop).Item("ImageName")) & "' " & _
                                           " style='margin-top: 2px; cursor: pointer' border='0' />")
                            Response.Write("</td>")
                            Response.Write("</tr>")
                            ' -----------------------------------------------------------------

                            Response.Write("</table>")
                        Else : Response.Write("&nbsp;")
                        End If

                        Response.Write("</td>")
                        intLoop += 1 : iCol += 1
                    Loop
                    Response.Write("</tr>") : iRow += 1
                End While
                Response.Write("</table>")
                Response.Write("</div>")
                Response.Write("</td>")
            End If
            ' =============END List of SR Images ========================================================

            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_SREDIEntryAdvance_EDIImages() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' -- Get Object Values to Save ------------------------------------
            scScript.Append("function jsOnSave_EDIImages() { " & vbNewLine)
            scScript.Append("   var i, iLength = 0, sSaveStr='';" & vbNewLine)
            scScript.Append("   iLength = getInteger(GetValueByID('hdImgEDIImage_Length')); " & vbNewLine)

            scScript.Append("   for(i=0; i < iLength; i++) {" & vbNewLine)
            scScript.Append("       sSaveStr += (IsBlank(sSaveStr) ? '' : '|') " & vbNewLine)
            scScript.Append("          + GetValueByID('hdEDIImgInsertDtl_' + i) " & vbNewLine)
            scScript.Append("   } // for " & vbNewLine)

            scScript.Append("   SetValueByID('hdSaveEDIImage', '', sSaveStr); " & vbNewLine)
            scScript.Append("   return true; 	 " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------            
            Return scScript
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            If Not SaveEDIDetails() Then Exit Sub

            LoadDataTables()
            intCloseMe = 0 : intRefresh = 1
        End Sub

        Private Function SaveEDIDetails() As Boolean
            Dim blnHdrDirty As Boolean
            Dim iIsMapped As Integer = 0

            strAutoMap = ""
            ' -- Get Data from Forms to DataTables ------------------------------------
            blnHdrDirty = GetSRHeader()
            ' -------------------------------------------------------------------------

            ' == Save Data ==========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Return False
            End If

            ' -- Save EDI Header ------------------------------------------------------

            If blnHdrDirty Then

                If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) <> "" _
                 AndAlso Trim(dtEDIHdr.Rows(0).Item("VendorID")) <> "" _
                 AndAlso Trim(dtEDIHdr.Rows(0).Item("MRID")) <> "" _
                 AndAlso Trim(dtEDIHdr.Rows(0).Item("ProductCategoryID")) <> "" _
                 AndAlso Trim(dtEDIHdr.Rows(0).Item("ProductID")) <> "" Then iIsMapped = 1

                strQry = " UPDATE EDIImportFileDataSR0 SET " & _
                    " CustomerID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                    " VendorID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                    " MRID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("MRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("MRID") & "'") & ", " & _
                    " ProductCategoryID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("ProductCategoryID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ProductCategoryID") & "'") & ", " & _
                    " SRItemID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("SRItemID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("SRItemID") & "'") & ", " & _
                    " ProductID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("ProductID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ProductID") & "'") & ", " & _
                    " " & _
                    " MasterComments = '" & Replace(dtEDIHdr.Rows(0).Item("MasterComments"), "'", "''") & "', " & _
                    " MasterDescription = '" & Replace(dtEDIHdr.Rows(0).Item("MasterDescription"), "'", "''") & "', " & _
                    " NewSR = " & Val(dtEDIHdr.Rows(0).Item("NewSR")) & ", " & _
                    " " & _
                    " MasterPrice = '" & Val(dtEDIHdr.Rows(0).Item("MasterPrice")) & "', " & _
                    " MasterRequestDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterRequestDt"))) & ", " & _
                    " MasterReceivedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterReceivedDt"))) & ", " & _
                    " MasterVendorDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterVendorDt"))) & ", " & _
                    " ProductPictureMultipleAction = '" & Replace(dtEDIHdr.Rows(0).Item("ProductPictureMultipleAction"), "'", "''") & "', " & _
                    " IsMapped = " & iIsMapped & ",recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & strpRowID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Header Information !!")
                    Return False
                End If
            End If
            ' -------------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ' =======================================================================================
            If Trim(strAutoMap) <> "" Then AutoMap()

            ErrorCode2Msg("")

            ' -- Try to Map -----------------------------------------------------------
            'EDIFxn.MapEDIData(Trim(dtEDIHdr.Rows(0).Item("EDIType")), strpRowID, "DEL0000008")
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

        Private Function AutoMap() As Boolean
            If Trim(strAutoMap) = "" Then Return True
            Dim iLoop As Integer
            Dim arrVal(), arrRow(), strQry As String
            arrVal = Split(strAutoMap, "~!|")
            strAutoMap = ""

            For iLoop = 0 To arrVal.Length - 1
                If Trim(arrVal(iLoop)) = "" Then Continue For
                arrRow = Split(Trim(arrVal(iLoop)), "|!~")
                If arrRow.Length < 9 Then ReDim Preserve arrRow(8)
                If Trim(arrRow(0)) = "" Then Continue For
                SaveValue2Table(Trim(arrRow(0)), Trim(arrRow(1)), Trim(arrRow(2)), Trim(arrRow(3)), Trim(arrRow(4)), Trim(arrRow(5)), Trim(arrRow(6)), Trim(arrRow(7)), Trim(arrRow(8)))
            Next

            strQry = ""
            strQry &= " EXEC EDIX_AutoMAP_S_Dates"
            strQry &= " EXEC EDIX_AutoMAP_S_BuyerComments"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                Return "Error on Auto Mapping."
            End If
            AutoMapSRMultipleImages_Spiral()

            Return True
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Private Function SaveValue2Table(ByVal sMasterType As String, ByVal sMasterID As String, ByVal sParentID As String, ByVal sEDIMasterDs As String, ByVal sNew_MasterRowID As String, ByVal sOld_MasterRowID As String, ByVal sCustomerID As String, ByVal sVendorID As String, ByVal sProductID As String) As String
            Dim strQry As String
            If Trim(sMasterType) = "" OrElse Trim(sEDIMasterDs) = "" Then
                Return "Could not map this value. Please try after some time. "
            End If

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If sMasterType.ToUpper = "ITEMMST" Then
                strQry = "EXEC EDIX_AutoMap_S_ItemID @LocID ='" & CommonFxn.ApplicationValues.Item("Location") & "' , @recUser ='" & CommonFxn.User.ID & "' ," & _
                         " @MapItemDescr = '" & Replace(sEDIMasterDs, "'", "") & "', @MapCustomerID = '" & sCustomerID & "', @MapVendorID = '" & sVendorID & "', " & _
                         " @MapProductID = '" & sProductID & "', @NewMapID = '" & sNew_MasterRowID & "', @OldMapID = '" & sOld_MasterRowID & "', @recType = 1 "
            Else
                strQry = " EXEC EDIX_AutoMap_Update	 @ProfileID ='S', " & _
                          " @MasterType = '" & sMasterType & "', @MasterID = '" & sMasterID & "', " & _
                          " @ParentID ='" & sParentID & "', @EDIMasterDs ='" & Replace(sEDIMasterDs, "'", "") & "', " & _
                          " @New_MasterRowID = '" & sNew_MasterRowID & "', @Old_MasterRowID = '" & sOld_MasterRowID & "', " & _
                          " @RecUser = '" & CommonFxn.User.ID & "', @Query='' "
            End If

          

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                Return "Error on inserting data. Please try after some time."
            End If


            Return ""
        End Function

        Private Sub AutoMapSRMultipleImages_Spiral()
            Dim strQry, strMultipleImage, arrMultipleImage(), strMultipleImageAction As String
            Dim iLoop, iInnerLoop, iArrLength As Integer
            Dim dt As DataTable

            strQry = ""
            iLoop = 0 : iInnerLoop = 0

            strQry = "SELECT md.pRowID, md.ProductPictureMultiple " & _
                " FROM EDIImportFileDataSR0 md " & _
                " INNER JOIN EDIUploadFileLog fl on fl.pRowID = md.EDIFileID   " & _
                " WHERE fl.EDIProfileID = 'DEL0000015'  " & _
                " AND ISNULL(ProductPictureMultiple,'') <> '' " & _
                " AND md.recProcessDt IS NULL AND md.recSkipDt IS NULL " & _
                " AND md.IsMapped = 1"

            Dataset = CommonFxn.GetData(strQry)

            If IsNothing(Dataset) OrElse Dataset.Tables.Count < 1 Then Exit Sub
            dt = Dataset.Tables(0)
            If dt.Rows.Count < 1 Then Exit Sub

            For iLoop = 0 To dt.Rows.Count - 1
                strMultipleImageAction = ""
                strMultipleImage = Trim(dt.Rows(iLoop).Item("ProductPictureMultiple"))
                arrMultipleImage = Split(strMultipleImage, "|")

                iArrLength = Val(arrMultipleImage.Length)
                If iArrLength < 1 Then Continue For

                For iInnerLoop = 0 To iArrLength - 1
                    strMultipleImageAction &= IIf(Trim(strMultipleImageAction) <> "", "|", "") & "0"
                Next

                If Trim(strMultipleImageAction) = "" Then Continue For

                strQry = " UPDATE EDIImportFileDataSR0 SET ProductPictureMultipleAction = '" & strMultipleImageAction & "' " & _
                    " WHERE pRowID = '" & Trim(dt.Rows(iLoop).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    Continue For
                End If
            Next

        End Sub
#End Region

#Region " Get Data "
        Private Function GetSRHeader() As Boolean
            Dim blnDirty As Boolean
            blnDirty = False : strAutoMap = ""
            If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) <> Trim(Request("hdCustomerID")) Then
                strAutoMap &= IIf(Trim(strAutoMap) <> "", "~!|", "") & "AssoHeader|!~01|!~|!~" & Trim(dtEDIHdr.Rows(0).Item("ClientName")) & "|!~" & Trim(Request("hdCustomerID")) & "|!~" & Trim(dtEDIHdr.Rows(0).Item("CustomerID"))
                dtEDIHdr.Rows(0).Item("CustomerID") = Trim(Request("hdCustomerID"))
                blnDirty = True
            End If

            If Trim(dtEDIHdr.Rows(0).Item("VendorID")) <> Trim(Request("hdVendorID")) Then
                strAutoMap &= IIf(Trim(strAutoMap) <> "", "~!|", "") & "AssoHeader|!~02|!~|!~" & Trim(dtEDIHdr.Rows(0).Item("VendorName")) & "|!~" & Trim(Request("hdVendorID")) & "|!~" & Trim(dtEDIHdr.Rows(0).Item("VendorID"))
                dtEDIHdr.Rows(0).Item("VendorID") = Trim(Request("hdVendorID"))
                blnDirty = True
            End If


            If Trim(dtEDIHdr.Rows(0).Item("MRID")) <> Trim(Request("cboMR")) Then
                strAutoMap &= IIf(Trim(strAutoMap) <> "", "~!|", "") & "SubTeamHeader|!~01|!~" & Trim(dtEDIHdr.Rows(0).Item("CustomerID")) & "|!~" & Trim(dtEDIHdr.Rows(0).Item("MRName")) & "|!~" & Trim(Request("cboMR")) & "|!~" & Trim(dtEDIHdr.Rows(0).Item("MRID"))
                dtEDIHdr.Rows(0).Item("MRID") = Trim(Request("cboMR"))
                blnDirty = True
            End If

            If Trim(dtEDIHdr.Rows(0).Item("ProductCategoryID")) <> Trim(Request("hdCategoryID")) Then
                strAutoMap &= IIf(Trim(strAutoMap) <> "", "~!|", "") & "GenMst|!~015|!~|!~" & Trim(dtEDIHdr.Rows(0).Item("ProductCategory")) & "|!~" & Trim(Request("hdCategoryID")) & "|!~" & Trim(dtEDIHdr.Rows(0).Item("ProductCategoryID"))
                dtEDIHdr.Rows(0).Item("ProductCategoryID") = Trim(Request("hdCategoryID"))
                blnDirty = True
            End If

            If Trim(dtEDIHdr.Rows(0).Item("ProductID")) <> Trim(Request("hdProductID")) Then
                strAutoMap &= IIf(Trim(strAutoMap) <> "", "~!|", "") & "Product|!~035|!~" & Trim(dtEDIHdr.Rows(0).Item("ProductCategoryID")) & "|!~" & Trim(dtEDIHdr.Rows(0).Item("Product")) & "|!~" & Trim(Request("hdProductID")) & "|!~" & Trim(dtEDIHdr.Rows(0).Item("ProductID"))
                dtEDIHdr.Rows(0).Item("ProductID") = Trim(Request("hdProductID"))
                blnDirty = True
            End If

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterDescription", Trim(Request("txtDescription")), blnDirty)

            If Trim(dtEDIHdr.Rows(0).Item("SRItemID")) <> Trim(Request("hdSRItemID")) Then
                strAutoMap &= IIf(Trim(strAutoMap) <> "", "~!|", "") & "ItemMst|!~|!~|!~" & Trim(dtEDIHdr.Rows(0).Item("MasterDescription")) & "|!~" & Trim(Request("hdSRItemID")) & "|!~" & Trim(dtEDIHdr.Rows(0).Item("SRItemID")) & "|!~" & Trim(dtEDIHdr.Rows(0).Item("CustomerID")) & "|!~" & Trim(dtEDIHdr.Rows(0).Item("VendorID")) & "|!~" & Trim(dtEDIHdr.Rows(0).Item("ProductID"))
                dtEDIHdr.Rows(0).Item("SRItemID") = Trim(Request("hdSRItemID"))
                blnDirty = True
            End If

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "NewSR", Val(Request("chkNewSR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterRequestDt", Trim(Request("txtRequestDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterReceivedDt", Trim(Request("txtReceivedDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterVendorDt", Trim(Request("txtVendorDt")), blnDirty, "D")

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPrice", Trim(Request("txtPrice")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterComments", Trim(Request("txtComments")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterDescription", Trim(Request("txtDescription")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ProductPictureMultipleAction", Trim(Request("hdSaveEDIImage")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "SampleRequestID", Trim(Request("hdSampleRequestID")), blnDirty)
            Return blnDirty
        End Function
#End Region

#Region " Process - Update Purchase Order "
        Private Sub btnProcess_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick
            If Not SaveEDIDetails() Then Exit Sub

            Dim EDIProc As New EDIUpdatePO(CommonFxn, strOptionID)
            ' ----- Process EDI Data ---------------------------------------------
            If Not EDIProc.AutoProcessSRHdr_Spiral(strpRowID) Then
                ErrorCode2Msg(EDIProc.ErrorMessage)
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            LoadDataTables()
            intCloseMe = 0 : intRefresh = 1
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SREDIEntryAdvance,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SREDIEntryAdvance', SREDIEntryAdvance, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ---------------------------------------------------------------------- 

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            sbScript.Append(BuildJScript_SREDIEntryAdvance_EDIImages())
            '' ---------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace
