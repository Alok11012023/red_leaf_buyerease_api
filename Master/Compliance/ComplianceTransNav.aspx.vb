Namespace BuyerEaseBH

    Partial Class ComplianceTransNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        '------------------------------------------------------------

        Public Dataset As New DataSet
        Public dtHdr As DataTable
        Public strOptionID, strRemoveStatus, strSearch, strVendorID, strVendorName, strCustomerID, _
            strpRowID, strValue, strParamString, strParamText, arrParamString() As String

        Public intDelete, intDtFormat, intOpenMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(ComplianceTransNav))
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '-----------------------------------------

            strOptionID = Trim(Request("OptionID"))
            strVendorID = Request("VendorID")
            strCustomerID = Request("CustomerID")
            intOpenMode = Val(Request("OpenMode"))
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            If Trim(Request("hdRowID")) <> "" Then strpRowID = Trim(Request("hdRowID"))

            If CommonFxn.User.ContactType = 2 Then
                strVendorID = CommonFxn.User.ContactID
            ElseIf CommonFxn.User.ContactType = 1 Then
                strCustomerID = CommonFxn.User.ContactID
            End If
            ' -- Get Vendor's Information --------------------------------------
            If Trim(strVendorID) <> "" Then strVendorName = FrontObject.RetrieveInfo("AssoHeader", "AssociateTypeID = '02' And pRowID = '" & strVendorID & "' ", "DisplayName")
            'If Trim(strVendorName) = "" Then Response.Redirect(CommonFxn.GErrorPage)
            ' ------------------------------------------------------------------
            ' -- Advance Search String -----------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' -----------------------------------------------------------------

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ----------------------------------------------------------------

            If Not Page.IsPostBack Then
                Buttgo_ServerClick(sender, e)
            End If

            FillData()

            Me.Title = "Vendor's Compliance for: " & Trim(strVendorName)
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub Buttgo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles Buttgo.ServerClick
           intSelectedPage = 0
        End Sub
#End Region

#Region " Load Data "
        Private Sub FillData(Optional ByVal strProcRange As String = "")
            Dim strSql, strValue As String

            ' -- Load Header ---------------------------------------------------------------
            strSql = "Select Vendor.pRowID As VendorID, Vendor.DisplayName As VendorName, " & _
                " ISNULL(ACHdr.VendorContact,'') as VendorContact, " & _
                " ISNULL(ACHdr.pRowID,'') as pRowID, ACHdr.AuditDate, " & _
                " ISNULL(ACHdr.Status,0) as Status, ISNULL(ACHdr.MarksObtained,0) as MarksObtained, ACHdr.recEnable, " & _
                " ISNULL(CCri.CriteriaDescr,'') As GradeAchieved, ISNULL(CCri.CriteriaDescription,'') As GradeAchievedDescription, ISNULL(CCri.Color,'white') As GradeColor, " & _
                " ISNULL(ACHdr.ComplianceID,'') as ComplianceID, ISNULL(CHdr.Descr,'') as ComplianceName, " & _
                " ISNULL(ACHdr.AuditTypeID,'') as AuditTypeID, ISNULL(sys.MainDescr,'') as AuditType, ACHdr.ReauditDate, " & _
                " ISNULL(ACHdr.InTime,'') as InTime, ISNULL(ACHdr.OutTime,'') as OutTime," & _
                " ISNULL(ACHdr.AuditorID,'') as AuditorID, ISNULL(Auditor.UserName,'') as AuditorName, " & _
                " ISNULL(CHdr.recUser,'') as ModifierID, ISNULL(Modifier.UserName,'') as ModifierName, ACHdr.recDt As ModifiedOn, " & _
                " ISNULL(CHdr.recAddUser,'') as CreatorID, ISNULL(Creator.UserName,'') as CreatorName, ACHdr.recAddDt As CreatedOn, " & _
                " ISNULL(ACHdr.LocationID,'') as LocationID,  ISNULL(Loc.DisplayName, '') As LocName, " & _
                " ISNULL(ACHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as CustomerName, " & _
                " ISNULL(ACHdr.Remarks,'') as Remarks, " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '72' And e1.ContextID = ACHdr.pRowID) As EnclCount " & _
                " From  AssoHeader Vendor " & _
                " Inner Join AssoComplianceHeader ACHdr on ACHdr.AssoMainID = Vendor.AssociateTypeID And ACHdr.VendorID = Vendor.pRowID " & _
                " Left Join ComplianceHeader CHdr on CHdr.pRowID = ACHdr.ComplianceID " & _
                " Left Join ComplianceCriteria CCri on CCri.HdrID = CHdr.pRowID And CCri.pRowID = ACHdr.ComplianceCriteriaID " & _
                " Left Join UserMaster Auditor on Auditor.pUserID = ACHdr.AuditorID " & _
                " Left Join UserMaster Modifier on Modifier.pUserID = ACHdr.recUser " & _
                " Left Join UserMaster Creator on Creator.pUserID = ACHdr.recAddUser " & _
                " Left Join AssoAddress Loc on Loc.pRowID = ACHdr.LocationID And Loc.AssoMainID = Vendor.AssociateTypeID and Loc.AssoID = Vendor.pRowID " & _
                " Left Join AssoHeader Cust on Cust.AssociateTypeID = '01' And Cust.pRowID = ACHdr.CustomerID " & _
                " Left Join SysData22 sys on sys.MainID = ACHdr.AuditTypeID  and sys.GenID = '17' " & _
                " Where 1=1 "
            If Trim(strVendorID) <> "" Then
                strSql &= " And Vendor.AssociateTypeID = '02' And Vendor.pRowID = '" & strVendorID & "' "
            End If
            If Trim(strCustomerID) <> "" Then
                strSql &= " And ISNULL(ACHdr.CustomerID,'') = '" & strCustomerID & "' "
            End If

            If Trim(strProcRange) <> "" Then strSql &= " And ACHdr.pRowID in (" & strProcRange & ") "

            '-- Quick Search-------------------------------------------------------------------------
            If Trim(TxtSearch.Value) <> "" Then
                strSql = strSql & " and (CHdr.Descr Like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                   " Or ACHdr.pRowID like '" & Replace(FrontObject.PadZeros(TxtSearch.Value, 3), "'", "''") & "%' " & _
                   " Or Vendor.DisplayName like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                   " Or ACHdr.VendorContact like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                   " Or sys.MainDescr like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                   " Or Auditor.UserName like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                   " Or CCri.CriteriaDescr like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                   " Or CCri.CriteriaDescription like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                   " Or ACHdr.MarksObtained like '" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                   " Or Loc.DisplayName like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                   " Or Cust.DisplayName like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                   " Or ACHdr.Remarks like '%" & Replace(TxtSearch.Value, "'", "''") & "%' ) "
            End If
            '-- End Quick Search---------------------------------------------------------------------

            '-- Advance Search ----------------------------------------------------------------------
            ' -- Period ------------------------------------
            Select Case Val(arrParamString(24))
                Case 1     ' 1 - Audit Date
                    strSql &= " And ACHdr.AuditDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, ACHdr.AuditDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                Case 2     ' 2 - Reaudit Date
                    strSql &= " AND Vendor.recEnable = 1 AND ACHdr.Status = 1 AND ACHdr.ReauditDate is not null "
                    strSql &= " And ACHdr.ReauditDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, ACHdr.ReauditDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                Case 98      ' 98 - Date Modified
                    strSql &= " And ACHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, ACHdr.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                Case 99 ' 99 - Date of Creation
                    strSql &= " And ACHdr.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, ACHdr.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ------------------------------

            ' -- Audit Type --------------------------------
            If Trim(arrParamString(25)) <> "" And Trim(arrParamString(25)) <> "0" Then strSql &= " And ACHdr.AuditTypeID = '" & arrParamString(25) & "' "
            ' -- End - Audit Type --------------------------

            ' -- Status ------------------------------------
            If Trim(arrParamString(26)) <> "" And Val(arrParamString(26)) <> "99" Then strSql &= " And ACHdr.Status = '" & Val(arrParamString(26)) & "' "
            ' -- End - Status ------------------------------

            ' -- Show Recent Only  & Reaudit Pending -------
            If Val(arrParamString(27)) > 0 Or Val(arrParamString(28)) > 0 Then
                If Val(arrParamString(27)) > 0 Then
                    strSql &= " AND Vendor.recEnable = 1 AND ACHdr.Status = 1 AND ACHdr.ReauditDate is not null "
                End If
                strSql &= " And ACHdr.VendorID +'|'+ ACHdr.ComplianceID not in " & _
                    "   (Select ACHdr1.VendorID +'|'+ ACHdr1.ComplianceID From AssoComplianceHeader ACHdr1 " & _
                    "       Where ACHdr1.VendorID = ACHdr.VendorID And ACHdr1.ComplianceID = ACHdr.ComplianceID  " & _
                    "           And ACHdr1.AuditDate >= ACHdr.AuditDate AND ACHdr1.pRowID <> ACHdr.pRowID) "
            End If
            ' -- End - Recent Only  ------------------------

            ' -- Comments ----------------------------------
            Select Case Val(arrParamString(29))
                Case 1        ' Have comments unread
                    strSql &= " And (Select Count(*) from Comment c1 " & _
                        "               Where c1.ContextType = '72' And c1.ContextID = ACHdr.pRowID " & _
                        "                       /* Comment Not Read by User */ " & _
                        "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                                Where cl1.CommentHdrID = c1.pRowID " & _
                        "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                        "           ) > 0 "
                Case 2        ' Have comments
                    strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                        " Where c1.ContextType = '72' And c1.ContextID = ACHdr.pRowID) > 0 "
                Case Else        'All
                    ' - DO Nothing
            End Select
            ' -- End - Comments ----------------------------

            '--------------------------------------------------------------------------------------

            ' -- Selection Criteria ------------------------

            'Customer
            strSql &= FrontObject.GetMultiSelectionHelp("ACHdr.CustomerID", Trim(arrParamString(81)))

            'Vendor
            strSql &= FrontObject.GetMultiSelectionHelp("ACHdr.VendorID", Trim(arrParamString(82)))

            'Location
            strSql &= FrontObject.GetMultiSelectionHelp("ACHdr.LocationID", Trim(arrParamString(83)))

            ' Compliance
            strSql &= FrontObject.GetMultiSelectionHelp("ACHdr.ComplianceID", Trim(arrParamString(84)))

            'Auditor    
            strSql &= FrontObject.GetMultiSelectionHelp("ACHdr.AuditorID", Trim(arrParamString(85)))
            ' -- End - Selection Criteria ------------------

            '-- End Advance Search ------------------------------------------------------------------

            strSql &= " Order by AuditDate Desc, ComplianceName "

            Dataset = CommonFxn.GetData(strSql)
            dtHdr = Dataset.Tables(0)

            ' ---Ashish [4-Jan=2007] To Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------


        End Sub
#End Region

#Region " Display Data "
        Public Sub FillGrid()
            If IsNothing(dtHdr) Then Exit Sub

            Dim iLoop, intStartRow, iCheckbox, iEnabled, iDisabled, intAllCommentCount, intUnreadCommentCount As Integer
            Dim strValue, strValue1, strValue2, strAnchorString As String
            Dim blnDelete, blnEnable, blnDisable As Boolean

            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnEnable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
            blnDisable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "027")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='4%' colspan='4' align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderRightWhite BorderTopSilver'>&nbsp;Audit No.&nbsp;</td>")
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Compliance&nbsp;</td>")
            If Trim(strVendorID) = "" Then Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Vendor&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Vendor Contact&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Audit Type&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Date of Audit&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Auditor&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Location&nbsp;</td>")

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~72~11")) > 0 Then Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;In-Time&nbsp;</td>")
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~72~12")) > 0 Then Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Out-Time&nbsp;</td>")

            Response.Write("<td nowrap width='2%'  colspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Grade&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Reaudit Date&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Remarks&nbsp;</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightSilver BorderTopSilver'>&nbsp;")
            If (blnDelete Or blnEnable Or blnDisable) Then
                Response.Write("Select")
                If dtHdr.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkSelectAll' id='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Details -----------------------------------------------------------------
            intStartRow = (intSelectedPage * intPageSize) : iCheckbox = 0 : iEnabled = 0 : iDisabled = 0
            For iLoop = intStartRow To dtHdr.Rows.Count - 1
                If iLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorString = "javascript:OpenComplianceEntry(2," & Chr(34) & dtHdr.Rows(iLoop).Item("pRowID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(iLoop).Item("VendorID") & Chr(34) & ")"

                Response.Write("<tr>")

                ' Icon
                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>")
                strValue = IIf(Val(dtHdr.Rows(iLoop).Item("recEnable")) < 1, FrontCommon.IconInfoTypeEnum.CrossBlue, IIf(Val(dtHdr.Rows(iLoop).Item("Status")) = 1, FrontCommon.IconInfoTypeEnum.AcceptIcon, FrontCommon.IconInfoTypeEnum.Hourglass))
                Response.Write("<img src='" & FrontObject.GetIcon(Val(strValue)) & "' />")
                Response.Write("</td>")

                ' Comment
                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(iLoop).Item("pRowID")) & Chr(34) & "," & Chr(34) & "72" & Chr(34) & "," & Chr(34) & FrontObject.FixURL(dtHdr.Rows(iLoop).Item("ComplianceName"), False) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
                intAllCommentCount = 0 : intUnreadCommentCount = 0
                strValue1 = POFxn.GetCommentIcon("72", Trim(dtHdr.Rows(iLoop).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                Response.Write("</td>")

                ' Enclosures
                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(iLoop).Item("pRowID")) & Chr(34) & "," & Chr(34) & "72" & Chr(34) & "," & Chr(34) & FrontObject.FixURL(dtHdr.Rows(iLoop).Item("ComplianceName"), False) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ")"
                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"
                If dtHdr.Rows(iLoop).Item("EnclCount") > 0 Then
                    strValue1 &= "icon_saveall.gif"
                Else : strValue1 &= "icon_saveallempty.gif"
                End If
                Response.Write("<td nowrap width='1%' align='center' valign='top' BorderRight BorderTop questext2'>")
                Response.Write("<img style='CURSOR: pointer' alt='" & Format(dtHdr.Rows(iLoop).Item("EnclCount"), "0") & " Enclosure(s)' src='" & strValue1 & "' onclick='" & strValue & "' />")
                Response.Write("</td>")

                ' Compliance ID
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = FrontObject.removeZeros(dtHdr.Rows(iLoop).Item("pRowID"), 3)
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Compliance Description
                Response.Write("<td align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Trim(dtHdr.Rows(iLoop).Item("ComplianceName"))
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Vendor Name
                If Trim(strVendorID) = "" Then
                    Response.Write("<td width='10%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                    strValue = Trim(dtHdr.Rows(iLoop).Item("VendorName"))
                    Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                    Response.Write("</td>")
                End If

                ' Vendor Contact
                Response.Write("<td width='8%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Trim(dtHdr.Rows(iLoop).Item("VendorContact"))
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Audit Type
                Response.Write("<td nowrap width='6%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Trim(dtHdr.Rows(iLoop).Item("AuditType"))
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Audit Date
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = CommonFxn.DateCheck.DateToString(dtHdr.Rows(iLoop).Item("AuditDate"), 1, True, False)
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Auditor Name
                Response.Write("<td align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Trim(dtHdr.Rows(iLoop).Item("AuditorName"))
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Location
                Response.Write("<td width='10%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Trim(dtHdr.Rows(iLoop).Item("LocName"))
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' In-Time
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~72~11")) > 0 Then
                    Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                    strValue = Trim(dtHdr.Rows(iLoop).Item("InTime"))
                    Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                    Response.Write("</td>")
                End If

                ' Out-Time
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~72~11")) > 0 Then
                    Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                    strValue = Trim(dtHdr.Rows(iLoop).Item("OutTime"))
                    Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                    Response.Write("</td>")
                End If

                ' Grade Color
                Response.Write("<td nowrap align='center' valign='middle' class=' BorderTop questext2'>")
                Response.Write("&nbsp;<span style='background-color:" & dtHdr.Rows(iLoop).Item("GradeColor") & "'>&nbsp;&nbsp;&nbsp;&nbsp;</span>&nbsp;")
                Response.Write("</td>")

                ' Grade
                Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Trim(dtHdr.Rows(iLoop).Item("GradeAchieved"))
                If Trim(strValue) <> "" Then
                    strValue &= " [" & dtHdr.Rows(iLoop).Item("MarksObtained") & "%]"
                    If Trim(dtHdr.Rows(iLoop).Item("GradeAchievedDescription")) <> "" Then strValue &= "<br /><span class='NinePX'>" & Trim(dtHdr.Rows(iLoop).Item("GradeAchievedDescription")) & "</span>"
                Else : strValue &= "<i>Pending</i>"
                End If
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Customer
                Response.Write("<td width='6%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Trim(dtHdr.Rows(iLoop).Item("CustomerName"))
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' ReAudit Date
                Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = CommonFxn.DateCheck.DateToString(dtHdr.Rows(iLoop).Item("ReauditDate"), 1, True, False)
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Remarks
                Response.Write("<td width='12%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                strValue = Trim(dtHdr.Rows(iLoop).Item("Remarks"))
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue & "</a>&nbsp;")
                Response.Write("</td>")

                ' Select Checkbox
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
                If blnDelete Or blnEnable Or blnDisable Then
                    strValue = "<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & dtHdr.Rows(iLoop).Item("pRowID") & "|" & Replace(dtHdr.Rows(iLoop).Item("ComplianceName"), "'", "&#39;") & "' />"
                    iCheckbox += 1
                Else : strValue = "&nbsp;"
                End If
                Response.Write("" & strValue & "</td>")

                Response.Write("</tr>")

                If Val(dtHdr.Rows(iLoop).Item("recEnable")) = 1 Then iEnabled += 1
                If Val(dtHdr.Rows(iLoop).Item("recEnable")) < 1 Then iDisabled += 1
            Next
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='9' align='right' valign='middle' class='BorderTopSilver questext2'>")
            Response.Write("&nbsp;&nbsp;&nbsp;<img alt='In-Progress' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) & "' />In-Progress&nbsp;")
            Response.Write("&nbsp;<img alt='Done' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />Done&nbsp;")
            Response.Write("&nbsp;<img alt='Cancelled' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) & "' />Cancelled&nbsp;")

            Response.Write("&nbsp;&nbsp;&nbsp;<img alt='No Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty) & "' />No Comments&nbsp;")
            Response.Write("&nbsp;<img alt='Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon) & "' />Comments&nbsp;")
            Response.Write("&nbsp;<img alt='Comments Unread' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed) & "' />Comments Unread&nbsp;")

            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap colspan='10' align='right' valign='middle' class='BorderTopSilver questext2'>")
            If blnEnable And iDisabled > 0 Then
                Response.Write("<input type='button' id='btnEnableJS' name='btnEnableJS' value='Rework' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(2,'Rework','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDisable And iEnabled > 0 Then
                Response.Write("<input type='button' id='btnDisableJS' name='btnDisableJS' value='Cancel' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(1,'Cancel','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDelete And iLoop > 0 Then
                Response.Write("<input type='button' id='btnRemoveJS' name='btnRemoveJS' value='Delete' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
#End Region

#Region " Delete, Enable, Disable "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk() As String

            iAction = Val(Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then
                    If intJobDone >= 0 Then
                        strQry = "Delete from AssoComplianceQues where HdrID = '" & arrChk(0) & "' "
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "AssoComplianceQues")
                    End If
                    If intJobDone >= 0 Then
                        strQry = "Delete from AssoComplianceDetail where HdrID = '" & arrChk(0) & "' "
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "AssoComplianceDetail")
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete from AssoComplianceHeader where pRowID = '" & arrChk(0) & "' "
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "AssoComplianceHeader")
                    End If
                ElseIf iAction = 1 Or iAction = 2 Then
                    strQry = "Update AssoComplianceHeader SET recEnable = " & (iAction - 1) & " " & _
                        " WHERE pRowID = '" & arrChk(0) & "' "
                    intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), IIf(iAction < 2, "Disabled", "Enabled"), "Compliance Audit Report")
                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intJobDone >= 0, 1, 0) & "`" & arrChk(1)
            Next
            FillData()
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ComplianceTransNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' Page.ClientScript.RegisterClientScriptInclude("DetectBrowserJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/detectbrowser.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('COMPLIANCEAUDITNAV', ComplianceTransNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction, sObj) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Compliance Audit Report.'); return;  }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Compliance Audit Report(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID(sObj, '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- Adding Compliance ----------------------------------------------
            sbScript.Append("function VendorSelected() {" & vbNewLine)
            sbScript.Append("   var sVendorID = GetValueByID('hdFromHelpVendorID');" & vbNewLine)
            sbScript.Append("   if(IsBlank(sVendorID)) return;" & vbNewLine)
            sbScript.Append("   OpenComplianceEntry(1,'', sVendorID);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- Compliance Entry -----------------------------------------------
            sbScript.Append("function OpenComplianceEntry(sMode, sRowID, sVendorID) {" & vbNewLine)
            If Trim(strVendorID) <> "" Then sbScript.Append("   sVendorID = '" & Trim(strVendorID) & "';" & vbNewLine)

            sbScript.Append("   if(IsBlank(sVendorID)) { " & vbNewLine)
            sbScript.Append("       jsOpenHelp('209', 'hdFromHelpVendorDs', 'hdFromHelpVendorID', 'btnFromHelpVendor', '', -1, 1, '');" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   var sParam = GetValueByID('TxtSearch');" & vbNewLine)
            sbScript.Append("   window.open(jRootPath+'/Master/Compliance/ComplianceTransEntry.aspx?OptionID=" & Trim(strOptionID) & "&VendorID='+sVendorID+'&AssoMainID=02&CustomerID=" & Trim(strCustomerID) & "&intMode='+sMode+'&pRowID='+sRowID+'&Param='+sParam+'');" & vbNewLine)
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
