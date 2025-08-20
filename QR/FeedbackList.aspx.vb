Imports C1.Web.UI.Controls.C1Menu

Namespace BuyerEaseBH

    Partial Class FeedbackList
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public DicCapFxn As DictionaryCaption
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtItem, dtFormConfig As DataTable

        Public strOptionID, strpRowID, strPOItemDtlRowID, strActivityID, strMaterialID, strItemTypeID, strRemoveStatus, strItemID, arrParamString(), strParamstring As String
        Public strParamText, sValue, sValue2 As String
        Public intMode, intDtFormat, intOpenMode, intMaxIntimationExpireDuration As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public IsPOApprovalEnabled, blnCanAccept, blnSync As Boolean

#Region " Page Load "
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(FeedbackList))
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '-----------------------------------------

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("RowID"))
            strPOItemDtlRowID = Trim(Request("POItemDtlRowID"))
            strActivityID = Trim(Request("ActivityID"))
            strMaterialID = Trim(Request("MaterialID"))
            strItemTypeID = Trim(Request("ItemTypeID"))
            intOpenMode = Val(Request("OpenMode"))
            If Trim(Request("hdRowID")) <> "" Then strpRowID = Trim(Request("hdRowID"))

            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

            strParamstring = Trim(Request("ParamInfo"))
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            intMaxIntimationExpireDuration = Val(CommonFxn.Company.Company.Item("MaxIntimationExpireDuration"))
            blnCanAccept = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026") ' AndAlso intMaxIntimationExpireDuration > 0

            ' -- Added by Mohit On 18 Feb 2015 to Support Offline Inspection Synchronization
            blnSync = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "030") AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~68")) > 0

            ' -- Advance Search String -------------------------------------
            If Trim(Request("hdParam")) <> "" Then strParamstring = Trim(Request("hdParam"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamstring.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            ' --------------------------------------------------------------
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020"), 2, 0)

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtDtl = FillData()

            DicCapFxn.LoadDictionaryCaption("51")
            Me.Title = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~318")
            btnSearchGo.Value = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~42")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("FEEDBACKLISTDETAILS")
            BuildFeedBackListMenu()
            BuildClientSideScript()
        End Sub

        Private Sub BuildFeedBackListMenu()
            Dim strQry As String
            mnuFeedBackList.DisplayVisible = False

            mnuFeedBackList.Items.Clear()
            Dim c1MenuItem As New C1MenuItem

            ' --- Build Add Menu ----------------------------------------------------------
            If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") AndAlso CommonFxn.User.ContactType < 1 Then
                strQry = "SELECT 0 As ID, Convert(int, null) As Parent_ID,  Convert(nvarchar(255), N'" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~01") & "') As Title, " & _
                    " '" & IIf(CommonFxn.User.ScreenType > 0 AndAlso Trim(strActivityID) = "", "", "javascript:AddInspection(''" & Trim(strActivityID) & "'')") & "' As URL, '' As Image, 0 As Sequence , '' as chrval4 " & _
                    " WHERE 1=1 "

                If Trim(strActivityID) = "" Then
                    strQry &= "           UNION               " & _
                       " SELECT DISTINCT Convert(int, Substring(POTnA.ActivityID,7,4)) As ID, 0 As Parent_ID,  ISNULL(gActivity.MainDescr,'') As Title, " & _
                       " 'javascript:AddInspection('''+POTnA.ActivityID+''')' As URL, '' As Image, Substring(POTnA.ActivityID,7,4) As Sequence, gActivity.chrval4  " & _
                       " FROM POTnA " & _
                       " INNER JOIN GenMst gActivity On gActivity.GenID = '045' And gActivity.LocID='SYS' AND gActivity.pGenRowID = POTnA.ActivityID " & _
                       " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                       " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                       " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                       " WHERE POTnA.ActualDt IS NULL " & _
                       "   AND Convert(int,POHdr.Status) in (0,20,70) And POItemHdr.Status <= 20 " & _
                       "   AND POHdr.QRID IN (SELECT sd.SubTeamHdrID FROM SubTeamDtl sd " & _
                       "                    WHERE sd.SubTeamHdrID = POHdr.QRID AND sd.UserID = '" & Trim(CommonFxn.User.ID) & "' ) order by chrval4 , Sequence "
                End If
                Dataset = CommonFxn.GetData(strQry)
                FrontObject.CreateC1Menu(mnuFeedBackList, Dataset.Tables(0).DefaultView(), False)
            End If
            ' -----------------------------------------------------------------------------

            ' ========== Build Action Menu ==========================================================================
            c1MenuItem = FrontObject.CreateC1MenuItem(0, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~319"), "")
            mnuFeedBackList.Items.Add(c1MenuItem)
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 1, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~320"), "javascript:BulkAction(10,'" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~320")) & "','" & btnBulkUpdate.ClientID & "','" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~320")) & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 2, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~321"), "javascript:BulkAction(20,'" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~321")) & "','" & btnBulkUpdate.ClientID & "','" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~321")) & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 3, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~322"), "javascript:BulkAction(1,'" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~322")) & "','" & btnBulkUpdate.ClientID & "','" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~322")) & "')")

            If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "022") Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 4, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~22"), "javascript:BulkAction(91,'" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "00~22")) & "','" & btnBulkUpdate.ClientID & "','" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "00~22")) & "')")
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 5, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~23"), "javascript:BulkAction(92,'" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "00~23")) & "','" & btnBulkUpdate.ClientID & "','" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "00~23")) & "')")
            End If

            If blnCanAccept Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 6, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~323"), "javascript:BulkAction(26,'" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~323")) & "','" & btnBulkUpdate.ClientID & "','" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~323")) & "')")
            End If

            If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 8, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~21"), "javascript:BulkAction(7,'" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "00~21")) & "','" & btnBulkUpdate.ClientID & "','" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "00~21")) & "')")
            End If
            If blnSync Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 10, "Mark Ready for Sync", "javascript:BulkAction(8,'Mark Ready for Sync','" & btnBulkUpdate.ClientID & "','Mark Ready for Sync')")
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 11, "UnMark Ready for Sync", "javascript:BulkAction(9,'UnMark Ready for Sync','" & btnBulkUpdate.ClientID & "','UnMark Ready for Sync')")
            End If
            If CommonFxn.GetOption("301016063") Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 12, "Inspection Not Required", "javascript:BulkAction(11,'Inspection Not Required','" & btnBulkUpdate.ClientID & "','Inspection Not Required')")
            End If
            ' -----------------------------------------------------------------------------
            mnuFeedBackList.Items(mnuFeedBackList.Items.Count - 1).DisplayVisible = mnuFeedBackList.Items(mnuFeedBackList.Items.Count - 1).Items.Count > 0
            ' =========================================================================================================

            ' ========== Build Print Menu =============================================================================
            c1MenuItem = FrontObject.CreateC1MenuItem(1, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~43"), "")
            mnuFeedBackList.Items.Add(c1MenuItem)

            If CommonFxn.GetOption("401042") Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 1, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~12"), "javascript:OpenQRReport(0)")
            End If

            If CommonFxn.GetOption("401041") Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 2, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~13"), "javascript:OpenQRReport(1)")
            End If

            ' -----------------------------------------------------------------------------
            mnuFeedBackList.Items(mnuFeedBackList.Items.Count - 1).DisplayVisible = mnuFeedBackList.Items(mnuFeedBackList.Items.Count - 1).Items.Count > 0
            ' ==========================================================================================================

            mnuFeedBackList.DisplayVisible = mnuFeedBackList.Items.Count > 0
            mnuFeedBackList.ClickToOpen = CBool(CommonFxn.User.ScreenType)

        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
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

#End Region

#Region " Load Data "
        Public Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strQry As String

            strQry = LoadData(strList)

            Dataset = CommonFxn.GetData(strQry)
            FillData = Dataset.Tables(0)

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Function

        Public Function LoadData(Optional ByVal strList As String = "") As String
            Dim strQry, strPOWhere, strValue, strValue1 As String
            Dim intSearchType As Integer
            intSearchType = 0 : strPOWhere = ""
            strQry = " Select QRHdr.pRowID, QRHdr.InspectionDt, " & _
                " ISNULL(QRHdr.InspectionVersion, 0) As InspectionVersion, ISNULL(QRHdr.InspectionMode, 0) As InspectionMode, " & _
                " QRHdr.recApproveDt,ISNull(UMA.UserName,'') as ApprovedBy,  QRHdr.AQLFormula, " & _
                " ISNULL(QRHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer,  " & _
                " ISNULL(QRHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, QRHdr.VendorContact, " & _
                " ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, ISNULL(VenAddr.DisplayName,'') as VendorAddressDescr, " & _
                " ISNULL(QRHdr.QRID,'') as QRID, ISNULL(shQR.UserName,'') As QR,  " & _
                " ISNULL(QRHdr.InspectorID, '') as InspectorID, ISNULL(sdQR.UserName,'') as Inspector,  " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity,  " & _
                " ISNULL(QRHdr.SampleCodeID, '') as SampleCodeID, ISNULL(SampleSize.MainDescr,'') as SampleSizeDescr,  " & _
                " ISNULL(QRHdr.InspectionLevel, '') as InspectionLevelID,  " & _
                " InspectionLvlDescr = (Case ISNULL(InsLvl.InspAbbrv,'') When '' Then ISNULL(InsLvl.InspDescr,'') Else ISNULL(InsLvl.InspAbbrv,'') End), " & _
                " ISNULL(QRHdr.QLMajor,'') as QLMajorID, ISNULL(QLMajor.QualityLevel,'') As QualityMajorDescr,  " & _
                " ISNULL(QRHdr.QLMinor, '') as QLMinorID, ISNULL(QLMinor.QualityLevel,'') As QualityMinorDescr, " & _
                " ISNULL(QRHdr.TypeofInspection,'') as TypeofInspectionID, ISNULL(gmstTOI.MainDescr,'') as TypeofInspectionDescr,  " & _
                " ISNULL(QRHdr.InspectionPlan,'') as InspectionPlanID, ISNULL(gmstIP.MainDescr,'') as InspectionPlanDescr,  " & _
                " ISNULL(QRHdr.SamplingPlan,'') as SamplingPlanID, ISNULL(gmstSP.MainDescr,'') as SamplingPlanDescr,  " & _
                " QRHdr.AvailableQty, QRHdr.AllowedInspectionQty, QRHdr.InspectedQty, QRHdr.AcceptedQty,  " & _
                " QRHdr.CartonsPacked, QRHdr.AllowedCartonInspection, QRHdr.CartonsInspected,  " & _
                " QRHdr.CritialDefectsAllowed, QRHdr.MajorDefectsAllowed, QRHdr.MinorDefectsAllowed, " & _
                " QRHdr.CriticalDefect, QRHdr.MajorDefect,QRHdr.MinorDefect, ISNULL(QRHdr.Sync_Status, 0) As Sync_Status, QRHdr.OfflineAcceptanceDt, "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " (Case ISNULL(QRHdr.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " (Case ISNULL(QRHdr.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '0' End) As TeamMode, "
            Else
                strQry &= " [dbo].[GetQRTeamModeX] (QRHdr.QRID,QRHdr.pRowID,'" & CommonFxn.User.ID & "') As TeamMode, "
            End If

            strQry &= " (Select Count(*) from Enclosures e1 Where e1.ContextType = '71' And e1.ContextID = QRHdr.pRowID) As EnclCount, " & _
                " ISNULL(QRHdr.Status, '') as Status, ISNULL(sysStatus.MainDescr,'') As StatusDescr, " & _
                " DeviceType = ISNULL((Select Top 1 Case When ISNULL(h.DeviceType,'') = 'A' Then ' (Android App)' Else ' (Windows App)' End " & _
                "                       From OfflineAccessHistory h Where ISNULL(h.QRHdrID,'') = QRHdr.pRowID Order by TranxDate desc, ID desc),' (Windows App)')" & _
                " From QRFeedbackhdr QRHdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " Left Join AssoAddress VenAddr On VenAddr.pRowID = QRHdr.VendorAddress and AssoMainID='02' " & _
                " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityID " & _
                " Left Join GenMst SampleSize On SampleSize.pGenRowID = QRHdr.SampleCodeID " & _
                " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                " Left Join InsplvlHdr InsLvl On InsLvl.pRowId = QRHdr.InspectionLevel " & _
                " Left Join QualityLevel QLMajor On QLMajor.pRowId = QRHdr.QLMajor " & _
                " Left Join QualityLevel QLMinor On QLMinor.pRowId = QRHdr.QLMInor " & _
                " Left Join UserMaster UMA on UMA.pUserID=QRHdr.RecApproveUser " & _
                " Left Join genmst gmstTOI On gmstTOI.pgenrowid = QRHdr.TypeofInspection " & _
                " Left Join genmst gmstIP On gmstIP.pgenrowid = QRHdr.InspectionPlan " & _
                " Left Join genmst gmstSP On gmstSP.pgenrowid = QRHdr.SamplingPlan " & _
                " Where 1=1 "
            If strList <> "" Then strQry &= " And " & strList

            If CommonFxn.User.ContactType > 0 Then
                strQry &= " And " & IIf(CommonFxn.User.ContactType = 2, "QRHdr.VendorID", "QRHdr.CustomerID") _
                    & " = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then
                    strPOWhere &= "And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & " = '" & Trim(CommonFxn.User.AssoContactID) & "' "
                End If
            End If


            If Trim(strPOItemDtlRowID) <> "" Then
                strPOWhere &= " And POItemDtl.pRowID = '" & Trim(strPOItemDtlRowID) & "' "
                If Trim(strActivityID) <> "" Then strQry &= " And QRHdr.ActivityID = '" & Trim(strActivityID) & "' "

                If Trim(strMaterialID) <> "" Then strQry &= " AND QRHdr.pRowID in (SELECT QRPOItemHdr.QRHdrID " & _
                                                    "           FROM QRPOItemHdr " & _
                                                    "           WHERE QRPOItemHdr.QRHdrID = QRHdr.pRowID " & _
                                                    "               AND QRPOItemHdr.BaseMaterialID = '" & Trim(strMaterialID) & "' " & _
                                                    "           ) "
            End If

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(48)) <> "" Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(48)))
                intSearchType = 9 ' IIf(Trim(txtSearch.Value) <> "", Val(cboSearchType.Value), 9)             ' 0 ~ Inspection|1~PO|2~Item|9~All
                strValue1 = " And ( 1=0 "
                If InStr("__0__9__", "_" & intSearchType & "_") > 0 Then
                    strValue1 &= " Or ISNULL(QRHdr.pRowID,'') like '" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(QRHdr.VendorContact,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(VenAddr.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                        " Or ISNULL(VenAddr.Address,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                        " Or ISNULL(shQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                        " Or ISNULL(sdQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                        " Or ISNULL(gActivity.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                        " Or ISNULL(InsLvl.InspDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                        " Or ISNULL(InsLvl.InspAbbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                        " Or ISNULL(QLMajor.QualityLevel,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                        " Or ISNULL(QLMinor.QualityLevel,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                        " Or ISNULL(gmstTOI.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gmstIP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gmstSP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' "
                End If

                If intSearchType > 0 Then
                    strValue1 &= " Or QRHdr.pRowID in (Select QRPOItemDtl.QRHdrID From QRPOItemDtl " & _
                        "           Inner Join POItemDtl on POItemDtl.pRowID = QRPOItemDtl.POItemDtlRowID " & _
                        "           Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        "           Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                        "           Inner Join ItemMst on ItemMst.pRowID = POItemDtl.ItemID " & _
                        "           Inner Join GenMst gdP on gdP.pGenRowID = ItemMst.ProdID " & _
                        "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                        "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                        "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                        "           Where QRPOItemDtl.QRHdrID = QRHdr.pRowID " & _
                        "               And (1=0 "
                    If InStr("__1__9__", "_" & intSearchType & "_") > 0 Then
                        strValue1 &= "          Or POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' "

                    End If

                    If intSearchType > 1 Then
                        strValue1 &= "          Or ItemMst.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "               Or ItemMst.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%'  " & _
                            "               Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "               Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "               Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "               Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' "
                    End If
                    strValue1 &= ") )"
                End If
                strValue1 &= " ) "
                strQry &= strValue1
            End If
            ' --------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 3, 98, 99, 108, 109           ' 1 - Inspection Period; 98 - Date of Modified; 99 - Date of Creation; 108 -Intimation Sent; 109 - Vendors Acceptance On
                    strValue = IIf(Val(arrParamString(24)) = 109, "VendorAcceptanceOn", IIf(Val(arrParamString(24)) = 108, "VendorAcceptanceIntimation", IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 3, "recApproveDt", "InspectionDt")))))
                    strQry &= " And QRHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                             " And DateAdd(d, -1, QRHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 6, 7, 11, 12, 13, 14, 15, 17, 18           '' PO Dates
                    If Val(arrParamString(24)) = 6 Then         ' 6 - PO Receiving Period
                        strValue = "ISNULL(POHdr.ReciptDate,POHdr.recAddDt)"
                    ElseIf Val(arrParamString(24)) = 7 Then    ' 7 - Buyer PO Date
                        strValue = "ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)"
                    ElseIf Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "POItemHdr.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "POItemHdr.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "POItemHdr.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "POItemHdr.DeliveryDt"
                    End If

                    strPOWhere &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 16                     ' 16 - Shipment Planned for
                    strPOWhere &= " And POItemHdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                        "   Where vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                        "       And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "   ) "

                Case 30, 31, 32, 33, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                    strValue = IIf(Val(arrParamString(24)) < 50, "POTnA.EstimatedDt", "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)")
                    If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                    ElseIf InStr("--32--53--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                    ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                    Else : strValue1 = ""
                    End If

                    strPOWhere &= " And POItemDtl.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "   Where POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "       And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case Else       ' ALL
                    If Trim(strParamstring) = "" Then
                        strQry &= " And QRHdr.InspectionDt >= DateAdd(m,-1,getdate()) " & _
                            " And DateAdd(d, -1, QRHdr.InspectionDt) < DateAdd(m,1,getdate()) "
                    End If
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Activity --------------------------------------------
            If Trim(arrParamString(25)) <> "" Then strQry &= " and QRHdr.ActivityID = '" & Trim(arrParamString(25)) & "' "
            ' -- End - Activity --------------------------------------

            ' -- QR Status -------------------------------------------
            If Val(arrParamString(26)) < 999 And Val(arrParamString(26)) > 0 Then               ' All
                If Val(arrParamString(26)) = 994 Then           ' Close
                    strQry &= " And CONVERT(int,QRHdr.Status) in (20, 40, 45, 50, 60, 62, 65) "
                ElseIf Val(arrParamString(26)) = 995 Then       ' Rejected
                    strQry &= " And CONVERT(int,QRHdr.Status) IN (60, 62, 65) "
                ElseIf Val(arrParamString(26)) = 996 Then       ' Accepted (w/wo Deviation)
                    strQry &= " And CONVERT(int,QRHdr.Status) IN (40, 45, 50) "
                ElseIf Val(arrParamString(26)) = 997 Then       ' Approved
                    strQry &= " And QRHdr.recApproveDt IS NOT NULL "
                ElseIf Val(arrParamString(26)) = 998 Then       ' Pending for Approval
                    strQry &= " And QRHdr.recApproveDt IS NULL AND CONVERT(int,QRHdr.Status) in (40, 45, 50, 60, 62, 65) "

                ElseIf Val(arrParamString(26)) > 905 And Val(arrParamString(26)) < 920 Then       ' Intimation And Acceptance
                    ' 906 - Intimation Sent, Report yet Not Accepted
                    ' 907 - Vendor Acceptance Overdue even after 48 hrs
                    ' 909 - Vendor Acceptance Pending, Intimation Sent in less than 48
                    ' 916 - Inspection Report Accepted
                    ' 917 - Inspection Report Auto Accepted on behalf of Vendor
                    ' 919 - Inspection Report Accepted by Vendor

                    strQry &= " AND CONVERT(int,QRHdr.Status) in (20, 40, 45, 50, 60, 62, 65) "
                    strQry &= " And QRHdr.VendorAcceptanceIntimation IS NOT NULL "
                    If Val(arrParamString(26)) > 915 Then       '' Accepted
                        strQry &= " And QRHdr.VendorAcceptanceOn IS NOT NULL "
                        If Val(arrParamString(26)) = 917 Then       '' Accepted by Inspector
                            strQry &= " And QRHdr.VendorAppectanceByID IS NOT NULL "
                        ElseIf Val(arrParamString(26)) = 919 Then       '' Accepted by Vendor
                            strQry &= " And QRHdr.VendorAppectanceByID IS NULL "
                        End If
                    Else                                        '' Not Accepted
                        strQry &= " And QRHdr.VendorAcceptanceOn IS NULL "
                        If Val(arrParamString(26)) = 907 Then       '' Acceptance Overdue
                            strQry &= " And DATEDIFF(hh,QRHdr.VendorAcceptanceIntimation,getdate()) > " & Val(CommonFxn.Company.Company.Item("MaxIntimationExpireDuration")) & " "
                        ElseIf Val(arrParamString(26)) = 909 Then       '' Acceptance Pending, but Not Due
                            strQry &= " And DATEDIFF(hh,QRHdr.VendorAcceptanceIntimation,getdate()) <= " & Val(CommonFxn.Company.Company.Item("MaxIntimationExpireDuration")) & " "
                        End If
                    End If

                ElseIf Val(arrParamString(26)) = 991 Then         ' Open
                    strQry &= " And CONVERT(int,QRHdr.Status) IN (0, 10, 30) "
                Else                                            ' Status
                    strQry &= " And CONVERT(int,QRHdr.Status) = " & Val(arrParamString(26)) & " "
                End If
            End If
            ' -- End - QR Status -------------------------------------

            ' -- PO Status -------------------------------------------
            If Val(arrParamString(27)) > 0 Then
                Select Case Val(arrParamString(27))
                    Case 8                     ' 8 - Open
                        strPOWhere &= " And (Convert(int,POHdr.Status) = " & IIf(IsPOApprovalEnabled, 70, 0) & " AND POItemHdr.Status = 0) "
                    Case 20                     ' 20 - Hold
                        strPOWhere &= " And ( (Convert(int,POHdr.Status) in (20" & IIf(IsPOApprovalEnabled, ",0", "") & ") And ISNULL(POItemHdr.Status,0) in (0,20) ) Or (Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
                    Case 10                     ' 10 - Pending for Approval
                        strPOWhere &= " And (Convert(int,POHdr.Status) in (0) AND POItemHdr.Status <= 20) "
                    Case 70                     ' 70 - Approved
                        strPOWhere &= " And (Convert(int,POHdr.Status) in (70) AND POItemHdr.Status <= 20) "
                    Case 50                     ' 50 - Cancelled
                        strPOWhere &= " And ((POHdr.Status = '50' And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "
                    Case 65                     ' 65 - Closed
                        strPOWhere &= " And ( (POHdr.Status = '65' And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - PO Status -------------------------------------

            ' -- Comments --------------------------------------------
            If Val(arrParamString(28)) > 0 Then     ' Have comments
                strQry &= " And (Select Count(pRowID) from Comment c1 " & _
                    " Where c1.ContextType = '71' And c1.ContextID = QRHdr.pRowID "
                If Val(arrParamString(28)) = 1 Then     ' Unread Only
                    strQry &= " And c1.pRowID not in " & _
                        " (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "           Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & CommonFxn.User.ID & "') "
                End If
                strQry &= " ) > 0 "
            End If
            ' -- End - Comments --------------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(29)) <> "" Then strPOWhere &= " And POHdr.POLevelID = '" & Trim(arrParamString(29)) & "' "
            ' -- End - PO Level --------------------------------------

            ' -- Color Code ------------------------------------------
            If Val(arrParamString(30)) > 0 Then strPOWhere &= " And POHdr.ColorID = " & (Val(arrParamString(30)) - 1) & " "
            ' -- End - Color Code ------------------------------------

            ' -- PO QA Status ----------------------------------------
            If Trim(arrParamString(31)) <> "" Then strQry &= " And QRHdr.POQAStatusID = '" & Trim(arrParamString(31)) & "' "
            ' -- End - PO QA Status ----------------------------------

            ' -- Role ----------------------------------------
            Select Case Val(arrParamString(32))
                Case 1          ' Me As QR Team
                    strQry &= " AND QRHdr.QRID in (Select std.SubTeamHdrID From SubTeamDtl std " & _
                        " Where std.SubTeamHdrID = QRHdr.QRID And std.UserID = '" & Trim(CommonFxn.User.ID) & "') "

                Case 2          ' Me As Inspector
                    strQry &= " AND sdQR.UserID = '" & Trim(CommonFxn.User.ID) & "' "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - PO QA Status ----------------------------------

            ' -- Items in Inspection Report --------------------------
            If Val(arrParamString(33)) > 0 Then
                strQry &= " And QRHdr.pRowID " & IIf(Val(arrParamString(33)) = 2, "not in", "in") & " " & _
                    " (Select cQRDtl.QRHdrID from QRPOItemDtl cQRDtl " & _
                    " Where cQRDtl.QRHdrID = QRHdr.pRowID ) "
            End If
            ' -- End - Items -----------------------------------------

            ' -- Having Defects ---------------------------------------
            strValue1 = ""
            Select Case Val(arrParamString(35))
                Case 1          ' Have Critical Defects
                    strValue1 = " AND ISNULL(QRDCL.CriticalDefect,0) > 0 "
                Case 2          ' Have Major Defects
                    strValue1 = " AND ISNULL(QRDCL.MajorDefect,0) > 0 "
                Case 3          ' Have Minor Defects
                    strValue1 = " AND ISNULL(QRDCL.MinorDefect,0) > 0 "
                Case 9          ' Have Any Defects
                    strValue1 = " AND ISNULL(QRDCL.CriticalDefect,0) + ISNULL(QRDCL.MajorDefect,0) + ISNULL(QRDCL.MinorDefect,0) > 0 "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            '' Defect Group
            strValue1 &= FrontObject.GetMultiSelectionHelp("ISNULL(DM.DCLTypeID,QRDCL.DCLTypeID)", Trim(arrParamString(117)))

            If Trim(strValue1) <> "" Then
                strPOWhere &= " And QRPOItemHdr.pRowID in " & _
                    " (Select QRDCL.QRPOItemHdrID from QRAuditBatchDetails QRDCL " & _
                    "   LEFT JOIN DefectMaster DM on DM.pRowID = QRDCL.DefectID " & _
                    "   Where QRDCL.QRPOItemHdrID = QRPOItemHdr.pRowID " & Trim(strValue1) & ") "
            End If

            ' -- End - Having Defects --------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer, Buyer, Department, Customer Country
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.CustomerID", Trim(arrParamString(81)))
            strPOWhere &= FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
            strPOWhere &= FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
            strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "QRHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = QRHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

            ' Vendor; Location; Zone
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.VendorID", Trim(arrParamString(82)))
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.VendorContact", Trim(arrParamString(86)))
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.VendorAddress", Trim(arrParamString(87)))
            strQry &= FrontObject.GetMultiSelectionHelp("VenAddr.ZoneID", Trim(arrParamString(88)))

            ' Product Category
            If Trim(arrParamString(89)) <> "" Then
                strPOWhere &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(89)), "ItemMst.ProdID in (Select gdP.pGenRowID From GenMst gdP " & _
                    " Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                    " Where gdP.pGenRowID = ItemMst.ProdID ##WHERE## )")
            End If

            ' Product Sub Category
            If Trim(arrParamString(89)) <> "" Then
                strPOWhere &= FrontObject.GetMultiSelectionHelp("gdP.chrVal3", Trim(arrParamString(90)), "ItemMst.ProdID in (Select gdP.pGenRowID From GenMst gdP " & _
                    " Where gdP.pGenRowID = ItemMst.ProdID ##WHERE## )")
            End If

            ' Product 
            strPOWhere &= FrontObject.GetMultiSelectionHelp("ItemMst.ProdID", Trim(arrParamString(91)))

            ' Team, MR
            strPOWhere &= FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(92)))
            strPOWhere &= FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(93)))

            ' QR, Inspector
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.QRID", Trim(arrParamString(94)))
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.InspectorID", Trim(arrParamString(95)))

            ' LR, Q P A
            strPOWhere &= FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(96)))
            strPOWhere &= FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(97)))


            ' Season, Season + Part 
            strPOWhere &= FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(98)))
            strPOWhere &= FrontObject.GetMultiSelectionHelp("POHdr.SeasonID + ')SI(' + ISNULL(ItemMst.IntroCode2,'')", Trim(arrParamString(99)))

            ' PO Level, Project Name
            strPOWhere &= FrontObject.GetMultiSelectionHelp("POHdr.POLevelID", Trim(arrParamString(100)))
            strPOWhere &= FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(101)))

            ' Theme, Brand, Classification
            strPOWhere &= FrontObject.GetMultiSelectionHelp("ItemMst.ThemeID", Trim(arrParamString(102)))
            strPOWhere &= FrontObject.GetMultiSelectionHelp("ItemMst.BrandID", Trim(arrParamString(103)))
            strPOWhere &= FrontObject.GetMultiSelectionHelp("ItemMst.ClassificationID", Trim(arrParamString(104)))

            ' Base Material Category      
            strPOWhere &= FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(105)), "ItemMst.pRowID in (Select im.ItemID From vwItemMstMaterials im " & _
                " Inner Join MaterialMst mm On mm.pRowID = im.MaterialID " & _
                " Where im.ItemID = ItemMst.pRowID ##WHERE## )")

            ' Base Material    
            strPOWhere &= FrontObject.GetMultiSelectionHelp("im.MaterialID", Trim(arrParamString(106)), "ItemMst.pRowID in (Select im.ItemID From vwItemMstMaterials im " & _
                " Where im.ItemID = ItemMst.pRowID ##WHERE## )")

            ' Production Route, Composition, Quaoty Category
            strPOWhere &= FrontObject.GetMultiSelectionHelp("ItemMst.TnAID", Trim(arrParamString(107)))
            strPOWhere &= FrontObject.GetMultiSelectionHelp("ItemMst.ComposID", Trim(arrParamString(108)))
            strPOWhere &= FrontObject.GetMultiSelectionHelp("ItemMst.QCatgID", Trim(arrParamString(109)))

            ' Activity, QL Major; QL Minor; Inspection Level
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.ActivityID", Trim(arrParamString(110)))
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.QLMajor", Trim(arrParamString(111)))
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.QLMInor", Trim(arrParamString(112)))
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.InspectionLevel", Trim(arrParamString(113)))

            ' Type Of Inspection, Inspection Plan, Sampling Plan
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.TypeofInspection", Trim(arrParamString(114)))
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.InspectionPlan", Trim(arrParamString(115)))
            strQry &= FrontObject.GetMultiSelectionHelp("QRHdr.SamplingPlan", Trim(arrParamString(116)))
            '' Defect Group
            '' strQry &= FrontObject.GetMultiSelectionHelp("ISNULL(DM.DCLTypeID,QRDCL.DCLTypeID)", arrParamString(117))
            ' -- End - Selection Criteria ----------------------------

            ' -- PO Filter -------------------------------------------
            If Trim(strPOWhere) <> "" Then
                strQry &= " And QRHdr.pRowID in (Select QRPOItemHdr.QRHdrID From QRPOItemDtl " & _
                    "               Inner Join QRPOItemHdr on QRPOItemHdr.pRowID = QRPOItemDtl.QRPOItemHdrID " & _
                    "               Inner Join POItemDtl on POItemDtl.pRowID = QRPOItemDtl.POItemDtlRowID " & _
                    "               Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "               Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "               Inner Join ItemMst on ItemMst.pRowID = POItemDtl.ItemID " & _
                    "               Where QRPOItemHdr.QRHdrID = QRHdr.pRowID " & Trim(strPOWhere) & " ) "
            End If
            ' -- End - PO Filter -------------------------------------
            ' == End - Advance Search ======================================================================

            'strQry &= "Order By QRHdr.InspectionDt Desc, QRHdr.pRowID Desc "

            strQry = "select tbl.* from (" & strQry & ") tbl Where tbl.TeamMode >=0 " & _
                " Order By tbl.InspectionDt Desc, tbl.pRowID Desc "
            '------------------------------------------------------------------

            Return strQry
        End Function
#End Region

#Region " Display Data "
        Public Sub FillGrid()
            If IsNothing(dtDtl) OrElse dtDtl.Rows.Count < 1 Then Exit Sub

            Dim strPOString, strItemString, strQPA, strValue, strValue1, strValue2, strAnchorEntry, strShowNoShowValue As String
            Dim j, iColSpan, iTColSpan, intAllCommentCount, intUnreadCommentCount, intCanApprove, intApproved, iCheckbox As Integer
            Dim blnFail, blnShowDefects As Boolean
            Dim intExShowVendor, intExShowCustomer, intExShowInspector, intExShowQPA, intExShowAvailableQty, intExShowInspectedQty, intExShowAcceptedQty As FrontCommon.FormContentShow
            Dim intExShowInspectionLevel, intExShowQualityLevelMajor, intExShowQualityLevelMinor, intExShowInspectionType, intExShowInspectionPlan, intExShowSamplingPlan As FrontCommon.FormContentShow
            Dim intExShowCriticalDefect, intExShowMajorDefect, intExShowMinorDefect As FrontCommon.FormContentShow

            intExShowVendor = FrontObject.GetFormConfig(dtFormConfig, "Vendor")
            intExShowCustomer = FrontObject.GetFormConfig(dtFormConfig, "Customer")
            intExShowInspector = FrontObject.GetFormConfig(dtFormConfig, "Inspector")
            intExShowQPA = FrontObject.GetFormConfig(dtFormConfig, "QPA")

            intExShowAvailableQty = FrontObject.GetFormConfig(dtFormConfig, "AvailableQty")
            intExShowInspectedQty = FrontObject.GetFormConfig(dtFormConfig, "InspectedQty")
            intExShowAcceptedQty = FrontObject.GetFormConfig(dtFormConfig, "AcceptedQty")

            intExShowInspectionLevel = FrontObject.GetFormConfig(dtFormConfig, "InspectionLevel")
            intExShowQualityLevelMajor = FrontObject.GetFormConfig(dtFormConfig, "QualityLevelMajor")
            intExShowQualityLevelMinor = FrontObject.GetFormConfig(dtFormConfig, "QualityLevelMinor")
            intExShowInspectionType = FrontObject.GetFormConfig(dtFormConfig, "InspectionType")
            intExShowInspectionPlan = FrontObject.GetFormConfig(dtFormConfig, "InspectionPlan")
            intExShowSamplingPlan = FrontObject.GetFormConfig(dtFormConfig, "SamplingPlan")

            intExShowCriticalDefect = FrontObject.GetFormConfig(dtFormConfig, "CriticalDefect")
            intExShowMajorDefect = FrontObject.GetFormConfig(dtFormConfig, "MajorDefect")
            intExShowMinorDefect = FrontObject.GetFormConfig(dtFormConfig, "MinorDefect")


            iTColSpan = 11

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ================ Heading =================================================================
            ' Row 1
            Response.Write("<tr>")
            ' ---------------- Quantity ----------------------------------------------------------------
            Response.Write("<td colspan='8' rowspan='2' nowrap align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold SmallCaps'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~324") & "</td>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Team --------------------------------------------------------------------
            iColSpan = IIf(intExShowVendor > 0, 1, 0) + IIf(intExShowCustomer > 0, 1, 0) + IIf(intExShowInspector > 0, 1, 0) + IIf(intExShowQPA > 0, 1, 0)
            If iColSpan > 0 Then
                Response.Write("<td colspan='" & (iColSpan * 2) & "' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold SmallCaps'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~325") & "</td>")
                iTColSpan += (iColSpan * 2)
            End If
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Item --------------------------------------------------------------------
            Response.Write("<td colspan='2' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold SmallCaps'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~50") & "</td>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Pieces ------------------------------------------------------------------
            iColSpan = IIf(intExShowAvailableQty > 0, 1, 0) + IIf(intExShowInspectedQty > 0, 1, 0) + IIf(intExShowAcceptedQty > 0, 1, 0)
            If iColSpan > 0 Then
                Response.Write("<td colspan='" & (iColSpan * 2) & "' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold SmallCaps'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~326") & "</td>")
                iTColSpan += (iColSpan * 2)
            End If
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Inspection --------------------------------------------------------------
            iColSpan = IIf(intExShowInspectionLevel > 0, 1, 0) + IIf(intExShowQualityLevelMajor > 0, 1, 0) + IIf(intExShowQualityLevelMinor > 0, 1, 0) _
                + IIf(intExShowInspectionType > 0, 1, 0) + IIf(intExShowInspectionPlan > 0, 1, 0) + IIf(intExShowSamplingPlan > 0, 1, 0) _
                + IIf(intExShowCriticalDefect > 0, 1, 0) + IIf(intExShowMajorDefect > 0, 1, 0) + IIf(intExShowMinorDefect > 0, 1, 0)
            If iColSpan > 0 Then
                Response.Write("<td colspan='" & (iColSpan * 2) & "' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold SmallCaps'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~327") & "</td>")
                iTColSpan += (iColSpan * 2)
            End If

            ' ------------------------------------------------------------------------------------------
            If blnSync Then
                ' ---------------- Synchronization ---------------------------------------------------------
                Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold SmallCaps'>Sync Status</td>")
                ' ------------------------------------------------------------------------------------------
            End If

            'If blnDelete Then
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold SmallCaps'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~33"))
            If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkSelectAll' id='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
            Response.Write("</td>")
            ' End If
            Response.Write("</tr>")

            ' Row 2
            Response.Write("<tr>")

            ' ---------------- Team --------------------------------------------------------------------
            strShowNoShowValue = "name='exHdrVendor' id='exHdrVendor' style='display: " & IIf(intExShowVendor = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "Vendor" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~35") & "</td>")

            strShowNoShowValue = "name='exHdrCustomer' id='exHdrCustomer' style='display: " & IIf(intExShowCustomer = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "Customer" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~30") & "</td>")

            strShowNoShowValue = "name='exHdrInspector' id='exHdrInspector' style='display: " & IIf(intExShowInspector = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "Inspector" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~533") & "</td>")

            strShowNoShowValue = "name='exHdrQPA' id='exHdrQPA' style='display: " & IIf(intExShowQPA = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td nowrap " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "QPA" & Chr(34) & ")' " & _
                " align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightSilver XXSmall Bold'>" & _
                " " & Replace(Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~04"), " ", "&nbsp;<br />"), "'", "&#39;") & "</td>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Item --------------------------------------------------------------------
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~525") & "</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightSilver XXSmall Bold'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~328") & "</td>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Pieces ------------------------------------------------------------------
            strShowNoShowValue = "name='exHdrAvailableQty' id='exHdrAvailableQty' style='display: " & IIf(intExShowAvailableQty = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "AvailableQty" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & _
                           DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~122") & "</td>")

            strShowNoShowValue = "name='exHdrInspectedQty' id='exHdrInspectedQty' style='display: " & IIf(intExShowInspectedQty = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "InspectedQty" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & _
                           DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~131") & "</td>")

            strShowNoShowValue = "name='exHdrAcceptedQty' id='exHdrAcceptedQty' style='display: " & IIf(intExShowAcceptedQty = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "AcceptedQty" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightSilver XXSmall Bold'>" & _
                           DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~123") & "</td>")
            ' ------------------------------------------------------------------------------------------

            ' --------------- Inspection ---------------------------------------------------------------
            strShowNoShowValue = "name='exHdrInspectionLevel' id='exHdrInspectionLevel' style='display: " & IIf(intExShowInspectionLevel = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "InspectionLevel" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & _
                           Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~33"), " ", "&nbsp;<br />") & "</td>")

            strValue = Replace(Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~34")), " ", "<br />") & "<sup>" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~134")) & "</sup>"
            strValue2 = Replace(Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~34")), " ", "<br />") & "<sup>" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~134")) & "</sup>"

            strShowNoShowValue = "name='exHdrQualityLevelMajor' id='exHdrQualityLevelMajor' style='display: " & IIf(intExShowQualityLevelMajor = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "QualityLevelMajor" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & _
                            strValue & IIf(strValue <> strValue2, " " & strValue2, "") & "</td>")

            strValue = Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~34"), " ", "<br />") & "<sup>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~135") & "</sup>"
            strValue2 = Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~34"), " ", "<br />") & "<sup>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~135") & "</sup>"

            strShowNoShowValue = "name='exHdrQualityLevelMinor' id='exHdrQualityLevelMinor' style='display: " & IIf(intExShowQualityLevelMinor = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "QualityLevelMinor" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & _
                           strValue & IIf(strValue <> strValue2, " " & strValue2, "") & "</td>")

            strShowNoShowValue = "name='exHdrInspectionType' id='exHdrInspectionType' style='display: " & IIf(intExShowInspectionType = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "InspectionType" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & _
                           DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~05") & "</td>")

            strShowNoShowValue = "name='exHdrInspectionPlan' id='exHdrInspectionPlan' style='display: " & IIf(intExShowInspectionPlan = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "InspectionPlan" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & _
                           DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~36") & "</td>")

            strShowNoShowValue = "name='exHdrSamplingPlan' id='exHdrSamplingPlan' style='display: " & IIf(intExShowSamplingPlan = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "SamplingPlan" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & _
                           DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~37") & "</td>")

            strShowNoShowValue = "name='exHdrCriticalDefect' id='exHdrCriticalDefect' style='display: " & IIf(intExShowCriticalDefect = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "CriticalDefect" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & _
                           DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~329") & "</td>")

            strShowNoShowValue = "name='exHdrMajorDefect' id='exHdrMajorDefect' style='display: " & IIf(intExShowMajorDefect = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "MajorDefect" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightWhite XXSmall Bold'>" & _
                           DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~330") & "</td>")

            strShowNoShowValue = "name='exHdrMinorDefect' id='exHdrMinorDefect' style='display: " & IIf(intExShowMinorDefect = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
            Response.Write("<td " & strShowNoShowValue & " onclick='javascript:CloseTree(" & Chr(34) & "MinorDefect" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' class='silver BorderTopSilver BorderBottomSilver XXSmall Bold AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("<td " & strShowNoShowValue & " nowrap  align='center' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderRightSilver XXSmall Bold'>" & _
                           DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~331") & "</td>")
            ' ------------------------------------------------------------------------------------------
            Response.Write("</tr>")
            ' ==========================================================================================

            intCanApprove = 0 : intApproved = 0
            ' ============================ Columns Value ===============================================
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize) : iCheckbox = 0
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                strAnchorEntry = "javascript:jsCallMasterForm(" & Chr(34) & "QRE" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Val(dtDtl.Rows(j).Item("InspectionVersion")) & "," & Val(dtDtl.Rows(j).Item("InspectionMode")) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("ActivityID")) & Chr(34) & ")"
                blnFail = False
                ' -- If Cartons / Defects are applicable --------------------------------------------------
                '' 0~Show & Always Print|1~Show, but print if specified|2~Show, Do not print|7~Hide
                blnShowDefects = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.WorkmanshipAndDefectChecklist, Trim(dtDtl.Rows(j).Item("ActivityID"))) < 5
                ' -----------------------------------------------------------------------------------------

                ' -- Fetch PO Values -----------------------------------------------------------------------
                strPOString = "" : strItemString = "" : strQPA = ""
                strPOString = FetchPOValue(Trim(dtDtl.Rows(j).Item("pRowID")), Val(dtDtl.Rows(j).Item("AQLFormula")), strItemString, strQPA, blnFail)
                ' ------------------------------------------------------------------------------------------

                ' -- Verify if Inspection Failed -----------------------------------------------------------
                If dtDtl.Rows(j).Item("AQLFormula") = 0 Then            ' Report Level
                    blnFail = dtDtl.Rows(j).Item("CriticalDefect") > dtDtl.Rows(j).Item("CritialDefectsAllowed") _
                        Or dtDtl.Rows(j).Item("MajorDefect") > dtDtl.Rows(j).Item("MajorDefectsAllowed") _
                        Or dtDtl.Rows(j).Item("MinorDefect") > dtDtl.Rows(j).Item("MinorDefectsAllowed")
                End If
                ' ------------------------------------------------------------------------------------------

                Response.Write("<tr>")

                ' ---------------- Icons -------------------------------------------------------------------
                ' Status
                Response.Write("<td width='1%' align='left' valign='top' class='BorderBottom'>")
                If Val(dtDtl.Rows(j).Item("Status")) >= 60 And Val(dtDtl.Rows(j).Item("Status")) < 70 Then          '' 65- OnHold, Status <> 65- Rejected
                    strValue = FrontObject.GetIcon(IIf(Val(dtDtl.Rows(j).Item("Status")) <> 65, BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossRed, BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HandIcon))
                ElseIf Val(dtDtl.Rows(j).Item("Status")) = 40 Then                                                  '' Accepted
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon)
                ElseIf Val(dtDtl.Rows(j).Item("Status")) > 40 And Val(dtDtl.Rows(j).Item("Status")) <= 50 Then      '' Accepted with deviations
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed)
                ElseIf Val(dtDtl.Rows(j).Item("Status")) = 30 Then                                                  '' Feedback Inprogress
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.EditIcon)
                ElseIf Val(dtDtl.Rows(j).Item("Status")) = 20 Then                                                  '' Plan Aborted
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue)
                ElseIf Val(dtDtl.Rows(j).Item("Status")) = 10 Then                                                  '' Plan Ready
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue)
                Else                                                                                                '' Making A Plan
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass)
                End If

                strValue1 = Replace(Trim(dtDtl.Rows(j).Item("StatusDescr")), "'", "''")
                Response.Write("<img src='" & strValue & "' title='" & strValue1 & "' alt='" & strValue1 & "' />")
                If blnFail Then Response.Write("&nbsp;<span class='ErrorMessage Bold'>F</span>")
                Response.Write("</td>")

                ' QA Aprroval
                Response.Write("<td width='1%' align='left' valign='top' class='BorderBottom'>")
                If Not IsDBNull(dtDtl.Rows(j).Item("recApproveDt")) Then
                    Response.Write("<img alt = 'Approved' title = 'Approved' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.KeyIcon) & "' />")
                ElseIf Val(dtDtl.Rows(j).Item("Status")) >= 40 And Val(dtDtl.Rows(j).Item("Status")) < 70 Then
                    Response.Write("<img alt = '" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~332") & "' title = '" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~332") & "' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassKey) & "' />")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Observation
                Response.Write("<td width='1%' align='center' valign='top' class='BorderBottom'>")
                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "UDP" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "71" & Chr(34) & "," & Chr(34) & "QR " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ",0)"
                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_preview.gif"
                Response.Write("<img style='cursor: pointer' alt='Observation' src='" & strValue1 & "' onclick='" & strValue & "'>")
                Response.Write("</td>")

                ' Enclosures
                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "71" & Chr(34) & "," & Chr(34) & "QR " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"
                strValue1 &= IIf(Val(dtDtl.Rows(j).Item("EnclCount")) > 0, "icon_saveall.gif", "icon_saveallempty.gif")
                strValue2 = Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)"
                Response.Write("<td width='1%' align='center' valign='top' class='BorderBottom'>&nbsp;")
                Response.Write("<IMG style='CURSOR: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                Response.Write("&nbsp;</td>")

                ' Comments
                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "71" & Chr(34) & "," & Chr(34) & "QR " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
                intAllCommentCount = 0 : intUnreadCommentCount = 0
                strValue1 = POFxn.GetCommentIcon("71", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                Response.Write("<td width='1%' align='center' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                Response.Write("</td>")

                ' pRowID
                Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Date of Inspection 
                Response.Write("<td nowrap width='1%' align='left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("InspectionDt"), intDtFormat, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Activity
                Response.Write("<td width='1%' align='left' valign='top' class='BorderRightSilver BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("Activity")) & "</a>")
                Response.Write("&nbsp;</td>")
                ' ------------------------------------------------------------------------------------------

                ' ---------------- Team --------------------------------------------------------------------
                ' Vendor
                strShowNoShowValue = "name='exHdrVendor' id='exHdrVendor' style='display: " & IIf(intExShowVendor = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " align='left' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>")
                Response.Write(Trim(dtDtl.Rows(j).Item("Vendor")))
                If Trim(dtDtl.Rows(j).Item("VendorAddressDescr")) <> "" And Trim(dtDtl.Rows(j).Item("VendorAddressDescr")) <> Trim(dtDtl.Rows(j).Item("Vendor")) Then Response.Write(" / " & Trim(dtDtl.Rows(j).Item("VendorAddressDescr")))
                Response.Write("</a>&nbsp;</td>")

                ' Customer
                strShowNoShowValue = "name='exHdrCustomer' id='exHdrCustomer' style='display: " & IIf(intExShowCustomer = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " align='left' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("Customer")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' QR / Inspector
                strShowNoShowValue = "name='exHdrInspector' id='exHdrInspector' style='display: " & IIf(intExShowInspector = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " align='left' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>")
                Response.Write(Trim(dtDtl.Rows(j).Item("QR")))
                If Trim(dtDtl.Rows(j).Item("Inspector")) <> "" And Trim(dtDtl.Rows(j).Item("QR")) <> Trim(dtDtl.Rows(j).Item("Inspector")) Then Response.Write(" / " & Trim(dtDtl.Rows(j).Item("Inspector")))
                Response.Write("</a>&nbsp;</td>")

                ' Q P A
                strShowNoShowValue = "name='exHdrQPA' id='exHdrQPA' style='display: " & IIf(intExShowQPA = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & "  align='left' colspan='2' valign='top' class='BorderRightSilver BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(strQPA) & "</a>")
                Response.Write("&nbsp;</td>")
                ' ------------------------------------------------------------------------------------------

                ' ---------------- ITEM --------------------------------------------------------------------
                ' PO No
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(strPOString) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Item Reference
                Response.Write("<td align='left' valign='top' class='BorderRightSilver BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(strItemString) & "</a>")
                Response.Write("&nbsp;</td>")
                ' ------------------------------------------------------------------------------------------

                ' ---------------- Pieces ------------------------------------------------------------------
                ' Available Qty
                strShowNoShowValue = "name='exHdrAvailableQty' id='exHdrAvailableQty' style='display: " & IIf(intExShowAvailableQty = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='right' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Format(dtDtl.Rows(j).Item("AvailableQty"), "##,##0.####") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Inspected Qty
                strShowNoShowValue = "name='exHdrInspectedQty' id='exHdrInspectedQty' style='display: " & IIf(intExShowInspectedQty = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>")
                If dtDtl.Rows(j).Item("AQLFormula") = 0 Then Response.Write("" & Trim(dtDtl.Rows(j).Item("SampleSizeDescr")) & "")
                Response.Write("</a>&nbsp;</td>")

                ' Inspected Qty
                strShowNoShowValue = "name='exHdrInspectedQty' id='exHdrInspectedQty' style='display: " & IIf(intExShowInspectedQty = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='right' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='" & IIf(dtDtl.Rows(j).Item("InspectedQty") < dtDtl.Rows(j).Item("AllowedInspectionQty"), "ErrorMessage", "questions") & "'  href='" & strAnchorEntry & "'>")
                Response.Write(Format(dtDtl.Rows(j).Item("InspectedQty"), "##,##0.####"))
                Response.Write("</a>&nbsp;</td>")

                ' Accepted Qty
                strShowNoShowValue = "name='exHdrAcceptedQty' id='exHdrAcceptedQty' style='display: " & IIf(intExShowAcceptedQty = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='right' colspan='2' valign='top' class='BorderRightSilver BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Format(dtDtl.Rows(j).Item("AcceptedQty"), "##,##0.####") & "</a>")
                Response.Write("&nbsp;</td>")
                ' ------------------------------------------------------------------------------------------


                '' Cartons Packed
                'Response.Write("<td align='right' valign='top' class='BorderRight BorderBottom'>")
                'If blnShowCartons Then Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Format(dtDtl.Rows(j).Item("CartonsPacked"), "##,##0") & "</a>")
                'Response.Write("&nbsp;</td>")

                '' Cartons Inspected
                'Response.Write("<td align='right' valign='top' class='BorderRight BorderBottom'>")
                'If blnShowCartons Then
                '    Response.Write("<a class='" & IIf(dtDtl.Rows(j).Item("CartonsInspected") < dtDtl.Rows(j).Item("AllowedCartonInspection"), "ErrorMessage", "questions") & "'  href='" & strAnchorEntry & "'>")
                '    Response.Write(Format(dtDtl.Rows(j).Item("CartonsInspected"), "##,##0"))
                'End If
                'Response.Write("</a>&nbsp;</td>")

                ' --------------- Inspection ---------------------------------------------------------------
                ' Inspection Level
                strShowNoShowValue = "name='exHdrInspectionLevel' id='exHdrInspectionLevel' style='display: " & IIf(intExShowInspectionLevel = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("InspectionLvlDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Quality Level (Major)
                strShowNoShowValue = "name='exHdrQualityLevelMajor' id='exHdrQualityLevelMajor' style='display: " & IIf(intExShowQualityLevelMajor = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("QualityMajorDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Quality Level (Minor)
                strShowNoShowValue = "name='exHdrQualityLevelMinor' id='exHdrQualityLevelMinor' style='display: " & IIf(intExShowQualityLevelMinor = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='center' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("QualityMinorDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Type Of Inspection
                strShowNoShowValue = "name='exHdrInspectionType' id='exHdrInspectionType' style='display: " & IIf(intExShowInspectionType = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("TypeofInspectionDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Inspection Plan
                strShowNoShowValue = "name='exHdrInspectionPlan' id='exHdrInspectionPlan' style='display: " & IIf(intExShowInspectionPlan = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("InspectionPlanDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Sampling Plan
                strShowNoShowValue = "name='exHdrSamplingPlan' id='exHdrSamplingPlan' style='display: " & IIf(intExShowSamplingPlan = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("SamplingPlanDescr")) & "</a>")
                Response.Write("</a>&nbsp;</td>")

                ' Critical Defect
                strShowNoShowValue = "name='exHdrCriticalDefect' id='exHdrCriticalDefect' style='display: " & IIf(intExShowCriticalDefect = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                If blnShowDefects Then
                    Response.Write("<a class='" & IIf(dtDtl.Rows(j).Item("CriticalDefect") > dtDtl.Rows(j).Item("CritialDefectsAllowed"), "ErrorMessage", "questions") & "'  href='" & strAnchorEntry & "'>")
                    If dtDtl.Rows(j).Item("AQLFormula") = 0 Then Response.Write(Format(dtDtl.Rows(j).Item("CriticalDefect"), "##,##0"))
                End If
                Response.Write("</a>&nbsp;</td>")

                ' Major Defect 
                strShowNoShowValue = "name='exHdrMajorDefect' id='exHdrMajorDefect' style='display: " & IIf(intExShowMajorDefect = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' colspan='2' valign='top' class='BorderRight BorderBottom'>")
                If blnShowDefects Then
                    Response.Write("<a class='" & IIf(dtDtl.Rows(j).Item("MajorDefect") > dtDtl.Rows(j).Item("MajorDefectsAllowed"), "ErrorMessage", "questions") & "'  href='" & strAnchorEntry & "'>")
                    If dtDtl.Rows(j).Item("AQLFormula") = 0 Then Response.Write(Format(dtDtl.Rows(j).Item("MajorDefect"), "##,##0") & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~564") & " " & Format(dtDtl.Rows(j).Item("MajorDefectsAllowed"), "##,##0"))
                End If
                Response.Write("</a>&nbsp;</td>")

                ' Minor Defect
                strShowNoShowValue = "name='exHdrMinorDefect' id='exHdrMinorDefect' style='display: " & IIf(intExShowMinorDefect = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                Response.Write("<td " & strShowNoShowValue & " width='1%' align='left' colspan='2' valign='top' class='BorderRightSilver BorderBottom'>")
                If blnShowDefects Then
                    Response.Write("<a class='" & IIf(dtDtl.Rows(j).Item("MinorDefect") > dtDtl.Rows(j).Item("MinorDefectsAllowed"), "ErrorMessage", "questions") & "'  href='" & strAnchorEntry & "'>")
                    If dtDtl.Rows(j).Item("AQLFormula") = 0 Then Response.Write(Format(dtDtl.Rows(j).Item("MinorDefect"), "##,##0") & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~564") & " " & Format(dtDtl.Rows(j).Item("MinorDefectsAllowed"), "##,##0"))
                End If
                Response.Write("</a>&nbsp;</td>")

                ' -- Offline Inspection Synchronization - Added by Mohit on 18 Feb 2015 --------------------
                If blnSync Then
                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRightSilver BorderBottom'>")
                    Response.Write(IIf(Val(dtDtl.Rows(j).Item("Sync_Status")) = 1, "Ready for Sync", _
                                       IIf(Val(dtDtl.Rows(j).Item("Sync_Status")) = 2, "Downloaded by inspector</br>" & dtDtl.Rows(j).Item("DeviceType"), _
                                           IIf(Val(dtDtl.Rows(j).Item("Sync_Status")) = 3, "Synchronized but not accepted</br>" & dtDtl.Rows(j).Item("DeviceType"), _
                                               IIf(Val(dtDtl.Rows(j).Item("Sync_Status")) = 4, "Accepted on <br>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("OfflineAcceptanceDt")) & "</br>" & dtDtl.Rows(j).Item("DeviceType"), "")))))
                    Response.Write("</td>")
                End If
                ' ------------------------------------------------------------------------------------------

                ' If blnDelete Then
                Response.Write("<td align='center' width='1%' valign='top' class='BorderRightSilver BorderBottom XXSmall'>&nbsp;")
                Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' />")
                iCheckbox += 1
                Response.Write("&nbsp;</td>")
                ' End If
                Response.Write("</tr>")
            Next

            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='" & iTColSpan & "' align='left' valign='middle' class='BorderTopSilver questext2'>")
            Response.Write("&nbsp;<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~333") & "' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) & "' />&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~322") & ";&nbsp;")
            Response.Write("&nbsp;<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~333") & "' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue) & "' />&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~320") & ";&nbsp;")
            Response.Write("&nbsp;<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~334") & "' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.EditIcon) & "' />&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~334") & ";&nbsp;")
            Response.Write("&nbsp;<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~123") & "' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~123") & ";&nbsp;")
            Response.Write("&nbsp;<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~335") & "' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed) & "' />&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~335") & ";&nbsp;")
            Response.Write("&nbsp;<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~321") & "' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) & "' />&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~321") & ";&nbsp;")
            Response.Write("&nbsp;<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~336") & "' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossRed) & "' />&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~336") & ";&nbsp;")
            Response.Write("&nbsp;<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~25") & "' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HandIcon) & "' />&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~25") & ";&nbsp;")
            Response.Write("&nbsp;<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~571") & "' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.KeyIcon) & "' />&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~571") & ";&nbsp;")
            Response.Write("&nbsp;<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~332") & "' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassKey) & "' />&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~332") & ";&nbsp;")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~384").Substring(0, 1) & "<span class='questext2'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~384").Substring(1) & ";</span>&nbsp;</span>")
            Response.Write("<br/>&nbsp;&nbsp;")
            Response.Write("<a id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow = 0 And IsApplicable > 0").Length > 0, "", "hidden") & "' " _
                & " href='javascript:RestoreFormContent()' class='questions XXSmall Bold'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~104") & "</a>")
            Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
            Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Function FetchPOValue(ByVal sQRHdrID As String, ByVal iAQLFormula As Integer, ByRef ItemString As String, ByRef QPAString As String, ByRef IsFail As Boolean) As String
            Dim jLoop, IsRed As Integer
            Dim sPOString, strSQL, strValue As String
            sPOString = "" : ItemString = "" : QPAString = "" : IsFail = False
            ' -- Get QR PO Item Details -------------------------------
            strSQL = " Select Dtl.pRowID, ISNULL(DtlItm.ItemNo,'') As ItemNo, " & _
                " PO.Status As POStatus, Hdr.Status As POItemStatus, " & _
                " Dtl.CriticalDefectsAllowed, Dtl.MajorDefectsAllowed, Dtl.MinorDefectsAllowed, " & _
                " Dtl.CriticalDefect, Dtl.MajorDefect, Dtl.MinorDefect, " & _
                " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                " ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(PO.QPAID,'') As QPAID,  ISNULL(shQPA.UserName,'') As QPA, " & _
                " ISNULL(Hdr.ColorID,''), ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(PODtl.ColorID,''), ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " ISNULL(gdResult_Overall.numVal1,0) As Overall_IsFail " & _
                " From QRPOItemDtl Dtl " & _
                " Inner Join POItemDtl PODtl  on PODtl.pRowID = Dtl.POItemDtlRowID  " & _
                " Inner Join POItemHdr Hdr on Hdr.pRowID = PODtl.POItemHdrID   " & _
                " Inner Join POHDR PO on PO.pRowID = Hdr.POID   " & _
                " Inner Join SubTeamHeader shQPA on shQPA.pRowID = PO.QPAID   " & _
                " Inner Join ItemMst DtlItm On DtlItm.pRowID = PODtl.ItemID  " & _
                " Left join GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
                " Left join GenMst genClr On genClr.pGenRowID = PODtl.ColorID And genClr.GenID = '010' " & _
                " LEFT JOIN QRPOItemDtl0 dtl0 On dtl0.QRHdrID = Dtl.QRHdrID  " & _
                "           AND ((dtl0.QRPOItemDtlID = Dtl.pRowID) " & _
                "               Or (dtl0.ItemID = PODtl.ItemID AND ISNULL(dtl0.ColorID,'') = ISNULL(PODtl.ColorID,'')))  " & _
                " LEFT JOIN GenMst gdResult_Overall On gdResult_Overall.GenID = '530' AND gdResult_Overall.pGenRowID = dtl0.Overall_InspectionResultID " & _
                " Where Dtl.QRHdrID = '" & Trim(sQRHdrID) & "' "
            Dataset = CommonFxn.GetData(strSQL)
            ' ---------------------------------------------------------

            ' --- If Item wise AQL && Any Item has failed -------------
            If iAQLFormula > 0 Then
                If iAQLFormula = 1 Then
                    strSQL = "CriticalDefect > CriticalDefectsAllowed Or MajorDefect > MajorDefectsAllowed Or MinorDefect > MinorDefectsAllowed"
                Else : strSQL = "Overall_IsFail > 0"
                End If
                IsFail = Dataset.Tables(0).Select(strSQL).Length > 0
            End If
            ' ---------------------------------------------------------

            For jLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                ' --- PO No. ------------------------
                IsRed = IIf(Val(Dataset.Tables(0).Rows(jLoop).Item("POStatus")) = 20 Or Val(Dataset.Tables(0).Rows(jLoop).Item("POStatus")) = 50, 1, 0)
                strValue = Trim(Dataset.Tables(0).Rows(jLoop).Item("PONO"))
                If Trim(strValue) = "" Then strValue = Trim(Dataset.Tables(0).Rows(jLoop).Item("IIPONo"))
                If Len(strValue) > 30 Then strValue = Mid(strValue, 1, 27) & "..."
                If InStr(sPOString, strValue) < 1 Then
                    sPOString &= IIf(Trim(sPOString) = "", "", ", ") _
                        & IIf(IsRed > 0, "<span class='ErrorMessage'>", "") & strValue & IIf(IsRed > 0, "</span>", "")
                End If
                ' ---------------------------------------------------------

                ' --- Item Ref --------------------------------------------
                IsRed = IIf(Val(Dataset.Tables(0).Rows(jLoop).Item("POItemStatus")) = 20 Or Val(Dataset.Tables(0).Rows(jLoop).Item("POItemStatus")) = 50, 1, 0)
                strValue = Trim(Dataset.Tables(0).Rows(jLoop).Item("CustomerItemRef"))
                If Trim(strValue) = "" Then
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strValue = Trim(Dataset.Tables(0).Rows(jLoop).Item("ItemNo"))
                    Else
                        strValue = FrontObject.removeZeros(Dataset.Tables(0).Rows(jLoop).Item("ItemNo"), 2)
                    End If
                End If

                If Trim(Dataset.Tables(0).Rows(jLoop).Item("ColorDescrDtl")) <> "" Then
                    strValue &= " (" & Trim(Dataset.Tables(0).Rows(jLoop).Item("ColorDescrDtl")) & ")"
                End If
                If InStr(ItemString, strValue) < 1 Then
                    ItemString &= IIf(Trim(ItemString) = "", "", ", ") _
                        & IIf(IsRed > 0, "<span class='ErrorMessage'>", "") & strValue & IIf(IsRed > 0, "</span>", "")
                End If
                ' ---------------------------------------------------------

                ' --- QPA -------------------------------------------------
                strValue = Trim(Dataset.Tables(0).Rows(jLoop).Item("QPA"))
                If InStr(QPAString, strValue) < 1 And Trim(strValue) <> "" Then
                    QPAString &= IIf(Trim(QPAString) = "", "", ", ") & strValue
                End If
                ' ---------------------------------------------------------
            Next


            Return sPOString
        End Function
#End Region

#Region " Delete, Set Status, Approve, Vendor Acceptance "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction As Int16
            Dim arrCheck() As String
            Dim blnSuccess As Boolean

            iAction = Val(Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                blnSuccess = False
                If iAction = 7 Then
                    blnSuccess = POFxn.RemoveQualityReport(arrCheck(i))
                ElseIf iAction = 26 Then
                    blnSuccess = SetVendorAcceptance(arrCheck(i))
                ElseIf iAction > 90 Then
                    blnSuccess = POFxn.SetQRApproveStatus(arrCheck(i), iAction = 91)
                    If blnSuccess Then
                        'blnSuccess = SetSyncStatus(arrCheck(i), 2)
                    End If
                ElseIf iAction = 1 Or iAction = 2 Or iAction = 10 Or iAction = 20 Then
                    blnSuccess = POFxn.SetQRStatus1(IIf(iAction < 10, 0, iAction), arrCheck(i))
                ElseIf iAction = 8 Then
                    blnSuccess = SetSyncStatus(arrCheck(i), 1)
                ElseIf iAction = 9 Then
                    blnSuccess = SetSyncStatus(arrCheck(i), 0)
                ElseIf iAction = 11 Then 'Update Not Applicable Activity Data'
                    blnSuccess = POFxn.NotApplicableTna(arrCheck(i))
                End If
                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(blnSuccess, 1, 0) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
            Next
            dtDtl = FillData()
        End Sub

        Private Function SetVendorAcceptance(ByVal sQRHdrID As String) As Boolean
            If Trim(sQRHdrID) = "" OrElse Not blnCanAccept Then Return False
            Dim strQry, strVal, strVendorHostAddress As String
            Dim ds As DataSet

            strVendorHostAddress = HttpContext.Current.Request.UserHostAddress

            ' -- Validate Details -----------------------------------------------
            strQry = "SELECT QRHdr.pRowID " & _
                " FROM QRFeedBackHdr QRHdr " & _
                " WHERE QRHdr.pRowID = '" & sQRHdrID & "' " & _
                "   AND Convert(INT, QRHdr.status) IN (20, 40, 45, 50, 60, 62, 65) " & _
                "   AND QRHdr.VendorAcceptanceIntimation IS NOT NULL  " & _
                "   AND QRHdr.VendorAcceptanceOn IS NULL "
            ' "   AND DATEDIFF(hh, QRHdr.VendorAcceptanceIntimation, getdate()) > " & intMaxIntimationExpireDuration & " "
            ds = CommonFxn.GetData(strQry)
            If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 OrElse Trim(ds.Tables(0).Rows(0).Item("pRowID")) = "" Then Return False
            ' -------------------------------------------------------------------

            ' -- Build User Details ---------------------------------------------
            strVal = ""
            If CommonFxn.User.ContactType < 1 Then
                strVal &= " VendorAppectanceByID = '" & CommonFxn.User.ID & "', VendorAppectanceByName = NULL, VendorAppectanceByEmail = NULL, "
            Else    '' If CommonFxn.User.ContactType = 2 Then
                strVal &= " VendorAppectanceByID = NULL, VendorAppectanceByName = '" & Replace(Trim(CommonFxn.User.Name), "'", "''") & "', VendorAppectanceByEmail = NULL, "
            End If
            ' -------------------------------------------------------------------

            ' -- Update Acceptance ----------------------------------------------
            strQry = " UPDATE QRFeedbackHdr SET " & _
                " VendorAcceptanceOn = getdate(), " & strVal & " " & _
                " VendorAcceptanceHostAddress = " & IIf(Trim(strVendorHostAddress) = "", "NULL", "'" & Replace(Trim(strVendorHostAddress), "'", "''") & "'") & ", " & _
                " VendorAcceptanceComment = NULL " & _
                " WHERE pRowID = '" & Trim(sQRHdrID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' -------------------------------------------------------------------

            Return True
        End Function

        Private Function SetSyncStatus(ByVal sQRHdrID As String, ByVal Status As Integer) As Boolean
            If Trim(sQRHdrID) = "" Then Return False
            Dim strQry As String
            Dim ds As DataSet

            ' -- Validate Details -----------------------------------------------
            'strQry = " SELECT QRHdr.pRowID " & _
            '    " FROM QRFeedBackHdr QRHdr " & _
            '    " WHERE QRHdr.pRowID = '" & sQRHdrID & "' " & _
            '    " AND Convert(INT, QRHdr.status) NOT IN (20, 40, 45, 50, 60) "
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~90")) = 0 Then
                If Status = 1 Then ' If`sync
                    ' If any Inspection Activity is pending then this Inspection should not be [Marked as Ready for Sync]
                    strQry = " Select ISNULL((Select Count(*) From POTnA a Where a.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                        "               And a.ActualDt is null And a.EstimatedDt is not null " & _
                        "               And DateDiff(dd, a.EstimatedDt, POTnA.EstimatedDt) > 0" & _
                        "               And CharIndex('SYS',Left(a.ActivityID,3)) > 0" & _
                        "               And a.recEnable = 1 " & _
                        "               And a.SubTeamID = POTnA.SubTeamID),0) " & _
                        "           As TnANotDoneCount " & _
                        " From QRFeedBackHdr QRHdr  " & _
                        " Inner Join QRPOItemHdr QRItemHdr On QRItemHdr.QRHdrID = QRHdr.pRowID" & _
                        " Inner Join QRPOItemDtl QRItem On QRItem.QRPOItemHdrID = QRItemHdr.pRowID" & _
                        " INNER JOIN POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID" & _
                        " LEFT JOIN POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID" & _
                        " Where QRHdr.pRowID = '" & sQRHdrID & "' AND Convert(INT, QRHdr.status) NOT IN (20, 40, 45, 50, 60)"

                    ds = CommonFxn.GetData(strQry)
                    If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 OrElse Val(ds.Tables(0).Rows(0).Item("TnANotDoneCount")) > 0 Then Return False
                End If
            End If
            ' -------------------------------------------------------------------

            ' -- Update Sync Status ---------------------------------------------
            strQry = " UPDATE QRFeedbackHdr SET " & _
                " Sync_Status = " & Status & "," & _
                " recDt = getDate() " & _
                " WHERE pRowID = '" & Trim(sQRHdrID) & "' And " & IIf(Status = 0, "Sync_Status > 0", "Sync_Status is null Or Sync_Status < 1")
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' -------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.FeedbackList,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('FEEDBACKLISTDETAILS', FeedbackList, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append("_gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction, sObj, sSecond) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '', strValue, strValue2 = '',Remark;" & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("       iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   if (iAction == 11) { // Get Cancle Resion" & vbNewLine)
            sbScript.Append("   Remark =prompt('Enter the Remarks ..!!'); " & vbNewLine)
            sbScript.Append("   if (Remark == '' ){" & vbNewLine)
            sbScript.Append("   alert('First Enter the Remark'); return;" & vbNewLine)
            sbScript.Append("   if(!confirm( strValue + ( strValue != strValue2 ? '\n\n ' + strValue2 : '') )) return;" & vbNewLine)
            sbScript.Append("  }" & vbNewLine)
            sbScript.Append("   else{ " & vbNewLine)
            sbScript.Append("   str +=  '|'+Remark " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append(" " & vbNewLine)
            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~337") & "'); return;  " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
           
            sbScript.Append("   else " & vbNewLine)
            sbScript.Append("   strValue = '" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~339") & " ' + sAction + ' " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~340") & "' " & vbNewLine)
            'sbScript.Append("   strValue2 = '" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~339") & " ' + sSecond + ' " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~340") & "' " & vbNewLine)
            sbScript.Append("   if(!confirm( strValue + ( strValue != strValue2 ? '\n\n ' + strValue2 : '') )) return;" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID(sObj,'','click','');" & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- Open PO Help to Add Inspection ---------------------------------
            sbScript.Append("function AddInspection(sActivityID) {" & vbNewLine)
            sbScript.Append("   window.open(jRootPath+'/QR/QRPOItemListHelp.aspx?OptionID=" & Trim(strOptionID) & "&POItemDtlRowID=" & Trim(strPOItemDtlRowID) & "&MaterialID=" & Trim(strMaterialID) & "&ItemTypeID=" & Trim(strItemTypeID) & "&intmode=1&QRHdrID=&ActivityID='+ sActivityID +'&AddQRPOString=');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Open QR Listing ------------------------------------------------
            sbScript.Append("function OpenQRReport(iRep) {" & vbNewLine)
            sbScript.Append("   jsOpenReport( ((iRep > 0) ? '220' : '120'), ((iRep > 0) ? '401041000' : '401042000'), 0, 0, 0, 0, '" & FrontObject.FixURL(Trim(strParamstring), False) & "', '" & FrontObject.FixURL(strParamText, False) & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If

            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace