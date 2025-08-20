Namespace BuyerEaseBH

    Partial Class ComplianceTransEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtHdr, dtCriteria As DataTable
        Public strOptionID, strpRowID, strVendorID, strAssoMainID, strCustomerID, strRemoveStatus, strAuditLog, strValue As String
        Public intOpenMode, intMode, intDtFormat, intSaveSuccess, intGrade As Int16
        Public blnCanApprove, blnCanEditMark As Boolean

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

#Region " Load Form "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(ComplianceTransEntry))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '---------------------------------------------------------------

            strOptionID = Trim(Request("OptionID"))
            intMode = Request("Mode")
            strpRowID = Trim(Request("pRowID"))
            strVendorID = Request("VendorID")
            strAssoMainID = Request("AssoMainID")
            strCustomerID = Request("CustomerID")
            intOpenMode = Val(Request("OpenMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Trim(Request("hdRowID")) <> "" Then strpRowID = Trim(Request("hdRowID"))

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)

            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return CallSubmit(0)")
            '' btnApprove.Attributes.Add("onclick", "return CallSubmit(1)")
            btnRework.Attributes.Add("onclick", "return CallSubmit(9)")
            Me.Title = "Compliance"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim drow As DataRow

            ''--Load header--------------------------------
            strQry = "Select ISNULL(ACHdr.pRowID,'') as pRowID, " & _
                " ISNULL(ACHdr.VendorID,'') as VendorID, ISNULL(Vendor.DisplayName,'') as VendorName, " & _
                " ISNULL(ACHdr.VendorContact,'') as VendorContact, " & _
                " ISNULL(ACHdr.ComplianceID,'') as ComplianceID, ISNULL(ACHdr.AuditTypeID,'') as AuditTypeID," & _
                " ISNULL(ACHdr.AuditorID,'') As AuditorID, ISNULL(Auditor.UserName,'') as AuditorName, " & _
                " ISNULL(ACHdr.LocationID,'') as LocationID, ISNULL(ACHdr.CustomerID,'') as CustomerID, " & _
                " ACHdr.AuditDate, ISNULL(ACHdr.InTime,'') as InTime, ISNULL(ACHdr.OutTime,'') as OutTime, " & _
                " ISNULL(ACHdr.Status,0) as Status, ReauditDate, ISNULL(ComplianceCriteriaID,'') As ComplianceCriteriaID, ISNULL(ACHdr.MarksObtained,0) as MarksObtained, " & _
                " ISNULL(CCri.CriteriaDescr,'') As GradeAchieved, ISNULL(CCri.Color,'white') As GradeColor, " & _
                " ISNULL(ACHdr.Remarks,'') as Remarks, ISNULL(ACHdr.Agency,'') as Agency, " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '72' And e1.ContextID = ACHdr.pRowID) As EnclCount, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ACHdr.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ACHdr.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName,  " & _
                " ISNULL(umAdd.UserName,'') As recAddUserName " & _
                " From AssoComplianceHeader ACHdr " & _
                " Inner Join AssoHeader Vendor on Vendor.pRowID = ACHdr.VendorID " & _
                " Left Join ComplianceCriteria CCri on CCri.HdrID = ACHdr.ComplianceID And CCri.pRowID = ACHdr.ComplianceCriteriaID " & _
                " Left Join UserMaster Auditor on Auditor.pUserID = ACHdr.AuditorID " & _
                " Left outer join UserMaster um On um.pUserID = ACHdr.recUser " & _
                " Left outer join UserMaster umAdd On umAdd.pUserID = ACHdr.recAddUser " & _
                " Where ACHdr.pRowID = '" & strpRowID & "' "
            ''-------------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            dtHdr = Dataset.Tables(0)

            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drow = dtHdr.NewRow()
                drow.Item("pRowID") = ""
                drow.Item("VendorID") = strVendorID
                drow.Item("VendorName") = FrontObject.RetrieveInfo("AssoHeader", "AssociateTypeID = '02' And pRowID = '" & strVendorID & "' ", "DisplayName")
                drow.Item("VendorContact") = ""
                drow.Item("ComplianceID") = ""
                drow.Item("AuditTypeID") = ""
                drow.Item("AuditorID") = CommonFxn.User.ID
                drow.Item("AuditorName") = CommonFxn.User.Name
                drow.Item("LocationID") = ""
                drow.Item("CustomerID") = strCustomerID
                drow.Item("AuditDate") = Now()
                drow.Item("InTime") = Format(Now, "HH:mm")
                drow.Item("OutTime") = Format(Now, "HH:mm")
                drow.Item("Status") = 0
                drow.Item("MarksObtained") = 0
                drow.Item("ComplianceCriteriaID") = ""
                drow.Item("GradeAchieved") = ""
                drow.Item("GradeColor") = "white"
                drow.Item("Remarks") = ""
                drow.Item("Agency") = CommonFxn.SystemValues.Item("CompanyName")
                dtHdr.Rows.Add(drow)
            Else
                intMode = 0
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recAddUserName"))
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                    strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                End If
            End If

            If Trim(dtHdr.Rows(0).Item("VendorID")) = "" Then Return False
            ''----------------------------------------------

            '--- Set Mode ----------------------------------
            blnCanEditMark = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "012")
            blnCanApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            Else
                intMode = IIf(dtHdr.Rows(0).Item("Status") <> 1 And CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            End If
            '-----------------------------------------------

            '--- Set Form Objects --------------------------
            If Not Page.IsPostBack Then
                LoadCombos()

                FrontObject.FindDropDown(cboCompliance, Trim(dtHdr.Rows(0).Item("ComplianceID")))
                FrontObject.FindDropDown(cboLocation, Trim(dtHdr.Rows(0).Item("LocationID")))
                FrontObject.FindDropDown(cboCustomer, dtHdr.Rows(0).Item("CustomerID"))
                FrontObject.FindDropDown(cboAuditType, Trim(dtHdr.Rows(0).Item("AuditTypeID")))
            End If
            cboCompliance.Visible = Trim(strpRowID) = "" And cboCompliance.Items.Count > 1
            cboLocation.Visible = intMode > 0 And cboLocation.Items.Count > 1
            cboCustomer.Visible = intMode > 0 And cboCustomer.Items.Count > 1
            cboAuditType.Visible = Trim(strpRowID) = "" And cboAuditType.Items.Count > 1

            btnUpdate.Visible = intMode <> 0
            btnCopy.Visible = intMode > 1 And Trim(strpRowID) <> "" And CommonFxn.User.ContactType < 1
            btnApprove.Visible = Trim(strpRowID) <> "" And blnCanApprove And dtHdr.Rows(0).Item("Status") <> 1
            btnRework.Visible = Trim(strpRowID) <> "" And blnCanApprove And dtHdr.Rows(0).Item("Status") = 1
            '-----------------------------------------------
            Return True
        End Function
        Private Sub LoadCombos()
            Dim strSql As String

            '-- Load Compliance -------------------------------
            strSql = " Select pRowID, Descr as Compliance " & _
                " From ComplianceHeader " & _
                " Where ParentID is null " & _
                " Order By Descr "
            '-- Load Vendor's Address -------------------------
            strSql &= "             " & Chr(253) & "            " & _
                " Select '' as pRowID, '[" & Trim(CommonFxn.SystemValues.Item("CompanyName")) & "]' as Location " & _
                "                   Union                   " & _
                " Select aa.pRowID, Location = aa.DisplayName +' ('+sys.SubDescr +')' " & _
                " From AssoAddress aa " & _
                " Inner Join sysData22 sys on sys.GenID = '33' And sys.MainID = aa.AssoMainID And sys.SubID = aa.AddrType " & _
                " Where aa.recEnable = 1 And aa.AssoMainID = '02' And aa.AddrType <= '30' And aa.AssoID = '" & IIf(Trim(strVendorID) = "", Trim(dtHdr.Rows(0).Item("VendorID")), Trim(strVendorID)) & "' " & _
                " Order By Location "
            '-- Load Audit Type -------------------------------
            strSql &= "             " & Chr(253) & "            " & _
                " Select MainID, MainDescr From SysData22 " & _
                " Where GenID = '17' " & _
                " Order By MainDescr "
            Dataset = CommonFxn.GetData(strSql)

            '--------------------------------------------------

            '-- Fill Combo ------------------------------------
            FrontObject.FillDropDown(cboCompliance, Dataset.Tables(0))
            FrontObject.FillDropDown(cboLocation, Dataset.Tables(1))
            FrontObject.FillAssociate(cboCustomer, "01", "[None]")
            FrontObject.FillDropDown(cboAuditType, Dataset.Tables(2))
            '-----------------------------------------------
        End Sub

#Region " Display Section & Sub-Section "
        Public Sub DisplayTree(Optional ByVal str0ParentID As String = "", Optional ByVal intDepth As Integer = 0)
            Dim strQry, strAnchorString, strValue, strLastComplianceRowID As String
            Dim intLoop, intHasChildren As Integer
            Dim dtTree As DataTable

            strQry = "Select cHdr.pRowID As ComplianceRowID, cHdr.Descr, " & _
                " cHdr.MaxRating as MasterMaxRating, cHdr.Rating, cHdr.Caption1, cHdr.Caption2, cHdr.SeqNo, " & _
                " ISNULL(acDtl.pRowID,'') As pRowID, ISNULL(acDtl.MaxRating,0) As MaxRating, ISNULL(acDtl.ActualRating,0) As ActualRating, " & _
                " ISNULL(acDtl.TotalInfo1,0) As TotalInfo1, ISNULL(acDtl.TotalInfo2,0) As TotalInfo2, " & _
                " ISNULL(acDtl.TotalMaxMarks,0) As TotalMaxMarks, ISNULL(acDtl.TotalObtMarks,0) As TotalObtMarks, " & _
                " ISNULL((Select Count(*) from ComplianceQuestion cQues Where cQues.HdrID = cHdr.pRowID),0) As QuestionCount " & _
                " From ComplianceHeader cHdr " & _
                " " & IIf(intMode > 0, " Left ", " Inner ") & " Join AssoComplianceDetail acDtl " & _
                "               on acDtl.ComplianceRowID = cHdr.pRowID And acDtl.HdrID = '" & strpRowID & "' " & _
                " Where cHdr.ParentID = '" & str0ParentID & "' " & _
                " Order By cHdr.SeqNo, cHdr.Descr "
            Dataset = CommonFxn.GetData(strQry)
            dtTree = Dataset.Tables(0)

            strLastComplianceRowID = ""
            For intLoop = 0 To dtTree.Rows.Count - 1
                If strLastComplianceRowID <> dtTree.Rows(intLoop).Item("ComplianceRowID") Then
                    strAnchorString = "href='javascript:NodeClicked(" & Chr(34) & dtTree.Rows(intLoop).Item("pRowID") & Chr(34) & ", " _
                        & Chr(34) & dtTree.Rows(intLoop).Item("ComplianceRowID") & Chr(34) & ", " _
                        & Chr(34) & intMode & Chr(34) & ")'"
                    intHasChildren = IIf(dtTree.Rows(intLoop).Item("QuestionCount") > 0 Or Trim(dtTree.Rows(intLoop).Item("Caption1")) & Trim(dtTree.Rows(intLoop).Item("Caption2")) <> "", 1, 0)

                    ' -- Put Section / Sub-Section heading ---------------------
                    Response.Write("<tr><td nowrap align='left' class='BorderLeft'>" & Replace(Space(4 * intDepth), " ", "&nbsp;") & "&nbsp;")
                    Response.Write("<a class='questext" & IIf(intDepth < 1, " Bold", "") & "' " & IIf(intHasChildren, strAnchorString, "") & ">" & dtTree.Rows(intLoop).Item("Descr") & "</a>")
                    Response.Write("&nbsp;&nbsp;</td>")
                    ' ----------------------------------------------------------

                    ' -- Put Rating and Additional Information -----------------
                    strValue = ""
                    'If dtTree.Rows(intLoop).Item("Rating") > 0 And dtTree.Rows(intLoop).Item("MaxRating") > 0 Then
                    '    strValue &= "Rating: " & Format(dtTree.Rows(intLoop).Item("ActualRating"), "##0") & "/" & Format(dtTree.Rows(intLoop).Item("MaxRating"), "##0")
                    'End If
                    If dtTree.Rows(intLoop).Item("Rating") > 0 And dtTree.Rows(intLoop).Item("MaxRating") > 0 Then
                        strValue &= "Rating: " & Format(dtTree.Rows(intLoop).Item("TotalObtMarks"), "##0") & "/" & Format(dtTree.Rows(intLoop).Item("TotalMaxMarks"), "##0")
                    End If
                    If Trim(dtTree.Rows(intLoop).Item("Caption1")) <> "" And dtTree.Rows(intLoop).Item("TotalInfo1") > 0 Then
                        strValue &= IIf(Trim(strValue) = "", "", ";&nbsp;&nbsp;") _
                            & Format(dtTree.Rows(intLoop).Item("TotalInfo1"), "##0") & " " & Trim(dtTree.Rows(intLoop).Item("Caption1"))
                    End If

                    If Trim(dtTree.Rows(intLoop).Item("Caption2")) <> "" And dtTree.Rows(intLoop).Item("TotalInfo2") > 0 Then
                        strValue &= IIf(Trim(strValue) = "", "", ";&nbsp;&nbsp;") _
                            & Format(dtTree.Rows(intLoop).Item("TotalInfo2"), "##0") & " " & Trim(dtTree.Rows(intLoop).Item("Caption2"))
                    End If

                    Response.Write("<td class='BorderRight' nowrap>" & Replace(Space(4 * intDepth), " ", "&nbsp;") & "&nbsp;")
                    Response.Write("<a class='questext" & IIf(intDepth < 1, " Bold", "") & "' " & IIf(intHasChildren, strAnchorString, "") & ">" & strValue & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")

                    DisplayTree(dtTree.Rows(intLoop).Item("ComplianceRowID"), intDepth + 1)
                End If
                strLastComplianceRowID = dtTree.Rows(intLoop).Item("ComplianceRowID")
            Next
        End Sub
#End Region
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function VerifyIfComplianceExist(ByVal strVendorID As String, ByVal strComplianceID As String, ByVal strCustomerID As String) As String
            Dim strQry, strComplianceStatus As String

            strComplianceStatus = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            ' -- Load Previously Configured Audits --------------------------
            strQry = " Select ISNULL(ACHdr.Status,0) as Status, ACHdr.AuditDate, ACHdr.ReAuditDate, " & _
                " ISNULL(ACHdr.Agency,'') as Agency, ISNULL(Auditor.UserName,'') as AuditorName, ISNULL(sys.MainDescr,'') as AuditType, " & _
                " ISNULL(Loc.DisplayName, '')  +' ('+sysLoc.SubDescr +')' As LocName, " & _
                " ISNULL(ACHdr.pRowID,'') as pRowID " & _
                " From AssoComplianceHeader ACHdr " & _
                " Left Join UserMaster Auditor on Auditor.pUserID = ACHdr.AuditorID " & _
                " Left Join SysData22 sys on sys.GenID = '17' And sys.MainID = ACHdr.AuditTypeID " & _
                " Left Join AssoAddress Loc on Loc.AssoMainID = '02' And Loc.AssoID = ACHdr.VendorID  And Loc.pRowID = ACHdr.LocationID " & _
                " Left  Join sysData22 sysLoc on sysLoc.GenID = '33' And sysLoc.MainID = Loc.AssoMainID And sysLoc.SubID = Loc.AddrType " & _
                " Where ACHdr.VendorID = '" & strVendorID & "' And ACHdr.ComplianceID = '" & strComplianceID & "' And ACHdr.CustomerID = '" & strCustomerID & "' " & _
                " Order by ACHdr.AuditDate Desc, ACHdr.Status Asc "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            If Dataset.Tables(0).Rows.Count > 1 Then
                strComplianceStatus &= "There are " & Format(Dataset.Tables(0).Rows.Count, "##,##0") _
                    & " audits scheduled / executed for the Vendor."
            Else
                If Dataset.Tables(0).Rows(0).Item("Status") = 1 Then
                    strComplianceStatus &= "Vendor had been audited on "
                Else
                    strComplianceStatus &= "The audit is scheduled for "
                End If
                strComplianceStatus &= CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(0).Item("AuditDate"), intDtFormat, True, True) _
                    & IIf(Trim(Dataset.Tables(0).Rows(0).Item("AuditorName")) = "", "", " by the auditor " & Trim(Dataset.Tables(0).Rows(0).Item("AuditorName"))) _
                    & IIf(Trim(Dataset.Tables(0).Rows(0).Item("Agency")) = "", "", " through the agency " & Trim(Dataset.Tables(0).Rows(0).Item("Agency")))
                If Not IsDBNull(Dataset.Tables(0).Rows(0).Item("ReAuditDate")) Then
                    strComplianceStatus &= " and a re-audit is scheduled for " _
                        & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(0).Item("ReAuditDate"), intDtFormat, True, True)
                End If
            End If

            strComplianceStatus &= "\n\nClick 'OK' to continue scheduling a new audit." _
                & "\nClick 'Cancel' to go back and review your selection." _
                & "\n\nYou may also 'View' the other audits by clicking at 'Other Audits'"

            Return strComplianceStatus
        End Function
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick, btnApprove.ServerClick
            Dim Qry As String

            ' -- Get Form Values to Datatables --------------------------
            GetComplianceHeader()
            ' -----------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Save Header Information --------------------------------
            If strpRowID = "" Then
                'Generate strpRowID
                strpRowID = CommonFxn.GenerateNewID("AssoComplianceHeader")
                'Inserting the Data
                Qry = "Insert into AssoComplianceHeader ( pRowID, LocID, VendorID, " & _
                    " AssoMainID, VendorContact, CustomerID, ComplianceID, AuditTypeID, " & _
                    " AuditDate, InTime, OutTime, LocationID, AuditorID, Remarks, " & _
                    " Agency, MarksObtained, ComplianceCriteriaID, Status, recAddUser, recUser, recEnable, recDirty) " & _
                    " Values ( '" & Trim(strpRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strVendorID & "', '" & strAssoMainID & "', " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("VendorContact")), "'", "''") & "', " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("CustomerID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "'") & ", " & _
                    " '" & Trim(dtHdr.Rows(0).Item("ComplianceID")) & "', " & _
                    " '" & Trim(dtHdr.Rows(0).Item("AuditTypeID")) & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AuditDate"), intDtFormat), intDtFormat) & ", " & _
                    " '" & Trim(dtHdr.Rows(0).Item("InTime")) & "', " & _
                    " '" & Trim(dtHdr.Rows(0).Item("OutTime")) & "', " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("LocationID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("LocationID")) & "'") & ", " & _
                    " " & IIf(dtHdr.Rows(0).Item("AuditorID") = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("AuditorID")) & "'") & ", " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("Remarks")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("Agency")), "'", "''") & "', " & _
                    " " & Val(dtHdr.Rows(0).Item("MarksObtained")) & ", " & _
                    " " & IIf(dtHdr.Rows(0).Item("ComplianceCriteriaID") = "", "null", "'" & Trim(dtHdr.Rows(0).Item("ComplianceCriteriaID")) & "'") & ", " & _
                    " 0, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                    " 1, 1) "
                If CommonFxn.ExecuteQuery(Qry, strpRowID, "Insertion", "AssoCompliance Header") < 0 Then
                    strpRowID = ""
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not insert the header record!")
                    Exit Sub
                End If
            Else
                Qry = " Update AssoComplianceHeader set " & _
                    " VendorContact = '" & Replace(Trim(dtHdr.Rows(0).Item("VendorContact")), "'", "''") & "', " & _
                    " CustomerID = " & IIf(Trim(dtHdr.Rows(0).Item("CustomerID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "'") & ", " & _
                    " AuditDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AuditDate"), intDtFormat), intDtFormat) & ", " & _
                    " InTime = '" & Trim(dtHdr.Rows(0).Item("InTime")) & "', " & _
                    " OutTime = '" & Trim(dtHdr.Rows(0).Item("OutTime")) & "', " & _
                    " LocationID = " & IIf(Trim(dtHdr.Rows(0).Item("LocationID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("LocationID")) & "'") & ", " & _
                    " AuditorID = " & IIf(dtHdr.Rows(0).Item("AuditorID") = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("AuditorID")) & "'") & ", " & _
                    " Remarks = '" & Replace(Trim(dtHdr.Rows(0).Item("Remarks")), "'", "''") & "', " & _
                    " Agency = '" & Replace(Trim(dtHdr.Rows(0).Item("Agency")), "'", "''") & "', " & _
                    " MarksObtained = " & Val(dtHdr.Rows(0).Item("MarksObtained")) & ", " & _
                    " ComplianceCriteriaID = " & IIf(dtHdr.Rows(0).Item("ComplianceCriteriaID") = "", "null", "'" & Trim(dtHdr.Rows(0).Item("ComplianceCriteriaID")) & "'") & ", " & _
                    " Status = " & IIf(UCase(sender.id) = "BTNAPPROVE", 1, 0) & ", " & _
                    " ReauditDate = " & IIf(UCase(sender.id) = "BTNAPPROVE", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReauditDate"), intDtFormat), intDtFormat), "Null") & ", " & _
                    " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & strpRowID & "' "
                If CommonFxn.ExecuteQuery(Qry, strpRowID, "Updation of Header ", "Compliance Header") < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update the header record!")
                    Exit Sub
                End If
            End If
            CommonFxn.ExecuteQuery("Commit Tran")

            If UCase(sender.id) = "BTNAPPROVE" Then
                intSaveSuccess = 7
                LoadDataTables()
            Else
                intSaveSuccess = 1
                LoadDataTables()
                ErrorCode2Msg()
            End If
        End Sub
        Protected Sub btnRework_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick
            Dim strQry As String

            strQry = "Update AssoComplianceHeader Set Status = 0 " & _
                " Where pRowID='" & strpRowID & "'"
            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Status Rework", "AssoComplianceHeader") < 0 Then
                ErrorCode2Msg("Could not set the Status.  Try later!")
                Exit Sub
            End If
            LoadDataTables()

        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) & Trim(strRemoveStatus) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode) _
                & IIf(Trim(str0ErrCode) <> "" And Trim(strRemoveStatus) <> "", " PLUS ", "") _
                & IIf(Trim(strRemoveStatus) <> "", "Some of the Address(es) could not be removed", "")
        End Sub

#Region " Get Data "
        Private Function GetComplianceHeader() As Boolean
            Dim blnDirty, blnMarksDirty As Boolean
            Dim strQry As String
            '' -- Get Header Information ----------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ComplianceID", Trim(cboCompliance.SelectedValue), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AuditDate", Trim(Request("txtDate")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LocationID", Trim(cboLocation.SelectedValue), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AuditorID", Trim(Request("hdAuditorID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorContact", Trim(Request("txtVenContact")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AuditTypeID", Trim(cboAuditType.SelectedValue), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustomerID", Trim(cboCustomer.SelectedValue), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InTime", Trim(Request("txtInTime")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OutTime", Trim(Request("txtOutTime")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ReauditDate", Trim(Request("txtReauditDate")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Trim(Request("txtRemarks")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Agency", Trim(Request("txtAgency")), blnDirty)

            If blnCanEditMark Then
                blnMarksDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MarksObtained", Trim(Request("txtMarksObtained")), False)
                If blnMarksDirty Then

                    ' -- Get Grade RowID ----------------------
                    strQry = " Select Top 1 pRowID, CriteriaDescr, SignDescr, Marks " & _
                        " From ComplianceCriteria " & _
                        " Where HdrID = '" & dtHdr.Rows(0).Item("ComplianceID") & "' And SignDescr = '>=' And Marks <= " & Val(dtHdr.Rows(0).Item("MarksObtained")) & " " & _
                        "                   Union                       " & _
                        " Select pRowID, CriteriaDescr, SignDescr, Marks " & _
                        " From ComplianceCriteria " & _
                        " Where HdrID = '" & dtHdr.Rows(0).Item("ComplianceID") & "' And SignDescr = '<' " & _
                        " Order by SignDescr Desc, Marks Desc "
                    Dataset = CommonFxn.GetData(strQry)
                    ' -----------------------------------------
                    If Dataset.Tables(0).Rows.Count > 0 Then
                        dtHdr.Rows(0).Item("ComplianceCriteriaID") = Dataset.Tables(0).Rows(0).Item("pRowID")
                    Else
                        dtHdr.Rows(0).Item("ComplianceCriteriaID") = ""
                    End If
                    blnDirty = True
                End If
            End If

            ''--------------------------------------------------------------
            Return blnDirty
        End Function
#End Region

#End Region

#Region " Copy Audit "
        Protected Sub btnCopy_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCopy.ServerClick
            Dim strQry, strNewpRowID, strNewDtlRowID As String
            Dim dtACHdr, dtACDtl As DataTable
            Dim intLoop As Integer

            ' ----------------------------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' --Load AssoComplianceHeader-------------------------------------------------------
            strQry = " Select VendorID, AssoMainID, VendorContact, " & _
                " ISNULL(CustomerID,'') As CustomerID, ComplianceID, " & _
                " ISNULL(ComplianceCriteriaID,'') As ComplianceCriteriaID, AuditTypeID, AuditDate, " & _
                " ISNULL(LocationID,'') As LocationID, ISNULL(AuditorID,'') As AuditorID, " & _
                " InTime, OutTime, Status, ReauditDate, " & _
                " MarksObtained, Remarks, Agency " & _
                " From AssoComplianceHeader " & _
                " Where pRowID = '" & strpRowID & "' "
            Dataset = CommonFxn.GetData(strQry)
            dtACHdr = Dataset.Tables(0)
            If dtACHdr.Rows.Count < 1 Then Exit Sub
            ' ----------------------------------------------------------------------------------

            ' --- Get Form Value ---------------------------------------------------------------
            FrontObject.SetValueToDataRow(dtACHdr.Rows(0), "AuditDate", Trim(Request("txtDate")), False, "D")
            FrontObject.SetValueToDataRow(dtACHdr.Rows(0), "LocationID", Trim(cboLocation.SelectedValue), False)
            FrontObject.SetValueToDataRow(dtACHdr.Rows(0), "AuditorID", Trim(Request("hdAuditorID")), False)
            FrontObject.SetValueToDataRow(dtACHdr.Rows(0), "VendorContact", Trim(Request("txtVenContact")), False)
            FrontObject.SetValueToDataRow(dtACHdr.Rows(0), "CustomerID", Trim(cboCustomer.SelectedValue), False)
            FrontObject.SetValueToDataRow(dtACHdr.Rows(0), "InTime", Trim(Request("txtInTime")), False)
            FrontObject.SetValueToDataRow(dtACHdr.Rows(0), "OutTime", Trim(Request("txtOutTime")), False)
            FrontObject.SetValueToDataRow(dtACHdr.Rows(0), "ReauditDate", Trim(Request("txtReauditDate")), False, "D")
            FrontObject.SetValueToDataRow(dtACHdr.Rows(0), "Remarks", Trim(Request("txtRemarks")), False)
            FrontObject.SetValueToDataRow(dtACHdr.Rows(0), "Agency", Trim(Request("txtAgency")), False)
            ' ----------------------------------------------------------------------------------

            ' === Insert AssoComplianceHeader ==================================================
            ' --- Create a new Audit -----------------------------------------------------------
            strNewpRowID = CommonFxn.GenerateNewID("AssoComplianceHeader")
            strQry = "Insert into AssoComplianceHeader ( pRowID, LocID, VendorID, " & _
                    " AssoMainID, VendorContact, CustomerID, ComplianceID, ComplianceCriteriaID, " & _
                    " AuditTypeID, AuditDate, InTime, OutTime, LocationID, AuditorID, " & _
                    " Remarks, Agency, Status, MarksObtained, " & _
                    " recAddUser, recUser, recEnable, recDirty) " & _
                    " Values ( '" & Trim(strNewpRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(dtACHdr.Rows(0).Item("VendorID")) & "', " & _
                    " '" & Trim(dtACHdr.Rows(0).Item("AssoMainID")) & "', " & _
                    " '" & Replace(Trim(dtACHdr.Rows(0).Item("VendorContact")), "'", "''") & "', " & _
                    " " & IIf(dtACHdr.Rows(0).Item("CustomerID") = "", "Null", "'" & Trim(dtACHdr.Rows(0).Item("CustomerID")) & "'") & ", " & _
                    " '" & Trim(dtACHdr.Rows(0).Item("ComplianceID")) & "', " & _
                    " " & IIf(dtACHdr.Rows(0).Item("ComplianceCriteriaID") = "", "null", "'" & Trim(dtACHdr.Rows(0).Item("ComplianceCriteriaID")) & "'") & ", " & _
                    " '" & Trim(dtACHdr.Rows(0).Item("AuditTypeID")) & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtACHdr.Rows(0).Item("AuditDate"), intDtFormat), intDtFormat) & ", " & _
                    " '" & Trim(dtACHdr.Rows(0).Item("InTime")) & "', " & _
                    " '" & Trim(dtACHdr.Rows(0).Item("OutTime")) & "', " & _
                    " " & IIf(dtACHdr.Rows(0).Item("LocationID") = "", "null", "'" & Trim(dtACHdr.Rows(0).Item("LocationID")) & "'") & ", " & _
                    " " & IIf(dtACHdr.Rows(0).Item("AuditorID") = "", "Null", "'" & Trim(dtACHdr.Rows(0).Item("AuditorID")) & "'") & ", " & _
                    " '" & Replace(Trim(dtACHdr.Rows(0).Item("Remarks")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtACHdr.Rows(0).Item("Agency")), "'", "''") & "', " & _
                    " 0, " & dtACHdr.Rows(0).Item("MarksObtained") & ", " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                    " 1, 1) "

            If CommonFxn.ExecuteQuery(strQry, strNewpRowID, "Insertion", "AssoCompliance Header") < 0 Then
                ErrorCode2Msg("Could not Copy Header Information !!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' ==================================================================================

            ' === Insert AssoComplianceDetail ==================================================
            ' --- Load Audit Details -----------------------------------------------------------
            strQry = " Select pRowID, HdrID, ComplianceRowID, MaxRating, ActualRating, " & _
                    " TotalInfo1, TotalInfo2, TotalMaxMarks, TotalObtMarks " & _
                    " From AssoComplianceDetail " & _
                    " Where HdrID = '" & strpRowID & "' "

            Dataset = CommonFxn.GetData(strQry)
            dtACDtl = Dataset.Tables(0)

            '-----------------------------------------------------------------------------------
            ' -------- Insert Audit Details ----------------------------------------------------
            For intLoop = 0 To dtACDtl.Rows.Count - 1
                strNewDtlRowID = CommonFxn.GenerateNewID("AssoComplianceDetail")
                strQry = "Insert into AssoComplianceDetail ( pRowID, LocID, " & _
                    " HdrID, ComplianceRowID, MaxRating, ActualRating, TotalInfo1, " & _
                    " TotalInfo2, TotalMaxMarks, TotalObtMarks, " & _
                    " recAddUser, recUser ) " & _
                    " Values ( '" & strNewDtlRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewpRowID & "', " & _
                    " '" & Trim(dtACDtl.Rows(intLoop).Item("ComplianceRowID")) & "', " & _
                    " " & dtACDtl.Rows(intLoop).Item("MaxRating") & ", " & _
                    " " & dtACDtl.Rows(intLoop).Item("ActualRating") & ", " & _
                    " " & dtACDtl.Rows(intLoop).Item("TotalInfo1") & ", " & _
                    " " & dtACDtl.Rows(intLoop).Item("TotalInfo2") & ", " & _
                    " " & dtACDtl.Rows(intLoop).Item("TotalMaxMarks") & ", " & _
                    " " & dtACDtl.Rows(intLoop).Item("TotalObtMarks") & ", " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"

                If CommonFxn.ExecuteQuery(strQry, strNewpRowID & "|" & strNewDtlRowID, "Audit Details Insertion", "AssoComplianceDetail") < 0 Then
                    ErrorCode2Msg("Could not Insert Audit Detail")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If

                If Not Insertquestext2(Trim(dtACDtl.Rows(intLoop).Item("pRowID")), strNewDtlRowID, strNewpRowID) Then
                    ErrorCode2Msg("Could not Insert Audit Particulars Detail")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If

            Next
            '-----------------------------------------------------------------------------------
            ' ==================================================================================

            CommonFxn.ExecuteQuery("Commit Tran")

            strpRowID = strNewpRowID
            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()

        End Sub
        Private Function Insertquestext2(ByVal strOldSectionID As String, ByVal strNewSectionID As String, ByVal strNewHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewQuesRowID As String
            Dim dtACQues As DataTable

            '--Load questext2 Detail------------------------------------------------------------
            strQry = " Select QuesID, Critical, MaxMarks, ObtainedMarks, " & _
                    " Applicable, Info1, Info2, Comments, Remarks " & _
                    " from AssoComplianceQues " & _
                    " Where HdrID= '" & strpRowID & "' " & _
                    " And SectionID = '" & strOldSectionID & "'"

            Dataset = CommonFxn.GetData(strQry)
            dtACQues = Dataset.Tables(0)
            '-----------------------------------------------------------------------------------

            '--Insert AssoComplianceQues--------------------------------------------------------
            For intLoop = 0 To dtACQues.Rows.Count - 1
                strNewQuesRowID = CommonFxn.GenerateNewID("AssoComplianceQues")

                strQry = "Insert into AssoComplianceQues (pRowID, LocID, " & _
                    " SectionID, HdrID, QuesID, Critical, MaxMarks, ObtainedMarks, " & _
                    " Applicable, Info1, Info2, Comments, Remarks, recAddUser, recUser) " & _
                    " Values ( '" & strNewQuesRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSectionID & "', '" & strNewHdrID & "', " & _
                    " '" & Trim(dtACQues.Rows(intLoop).Item("QuesID")) & "', " & _
                    " " & dtACQues.Rows(intLoop).Item("Critical") & ", " & _
                    " " & dtACQues.Rows(intLoop).Item("MaxMarks") & ", " & _
                    " " & dtACQues.Rows(intLoop).Item("ObtainedMarks") & ", " & _
                    " " & dtACQues.Rows(intLoop).Item("Applicable") & ", " & _
                    " " & dtACQues.Rows(intLoop).Item("Info1") & ", " & _
                    " " & dtACQues.Rows(intLoop).Item("Info2") & ", " & _
                    " '" & Replace(Trim(dtACQues.Rows(intLoop).Item("Comments")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtACQues.Rows(intLoop).Item("Remarks")), "'", "''") & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Insert Audit Particulars Detail")
                    Return False
                End If
            Next
            '-----------------------------------------------------------------------------------
            Return True
        End Function

#End Region

#Region "Client Side Script"

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder


            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ComplianceTransEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('COMPLIANCETRANSENTRY', ComplianceTransEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then
                sbScript.Append("   SetParentValueByID('hdRowID', '', '" & Trim(strpRowID) & "');" & vbNewLine)
                sbScript.Append("   SetParentAttributeByID('Buttgo', '', 'click', '');" & vbNewLine)
            End If

            If intSaveSuccess = 7 Then sbScript.Append("   CloseME();" & vbNewLine)

            If intOpenMode <> 1 And Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(780, screen.availHeight - 40, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region
    End Class

End Namespace
