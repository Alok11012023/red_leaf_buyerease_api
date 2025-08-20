Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH
    Partial Class Enquiry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtDtl, dtDigitals, dtCust, dtMR As DataTable
        Public dr(), Ndr As DataRow
        Public drTemp() As DataRow

        Public strOptionID, strpRowID, strRemoveStatus, strQry, strCommunityID, strDeptID As String
        Public strCommDescr, strPOTypeID, strPOTypeDescr, strPOEncl, strAuditLog, strValue, strToolTip As String
        Public intDtFormat, intMode, intButton, intCloseMe As Integer
        Public blnItemDirty, blnAdd, blnEdit As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(Enquiry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)


            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            If Trim(strpRowID) = "" Then
                strpRowID = Request("hdEnquiryID")
            End If
            intMode = IIf(Trim(strpRowID) <> "", 1, 0)  '0=New, 1=Existing

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If CommonFxn.User.ContactType > 0 Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                Exit Sub
            End If

            LoadData()
            ErrorCode2Msg()
            If Not IsPostBack AndAlso intMode = 0 Then
                LoadMRTeam()
                cboMRTeam_SelectedIndexChanged(sender, e)
            End If

            btnGenerate.Attributes.Add("onclick", "return CallSubmitButton()")

            If Trim(strpRowID) <> "" Then
                btnPrint.Attributes.Add("onclick", "return PrintDocs('ENQRPT', '" & strpRowID & "', 'ENQ', 1)")
            End If

            Me.Title = "Enquiry"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Sub LoadData()
            strQry = " Select ISNULL(MRTeam,'') As MRTeam, ISNULL(TeamID,'') As TeamID, ISNULL(CustomerID,'') As CustomerID, ISNULL(DeptID,'') As DeptID, EnquryType, " & _
                " ISNULL(Status,'00') As Status, ISNULL(en.EnqSource,'') As EnqSource, ISNULL(en.Subject,'') As Subject, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Team.TeamDescr,'') as Team, ISNULL(umMR.UserName,'') as MR, ISNULL(EnquiryDt,getDate()) As EnquiryDt" & _
                " From Enqury en " & _
                " Left Join AssoHeader Cust On Cust.pRowID = en.CustomerID " & _
                " Left Join TeamHdr Team On Team.pRowID = en.TeamID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = en.MRTeam " & _
                " Where en.pRowID = '" & Trim(strpRowID) & "'"

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)

            ' FollowUp Info
            strQry = " Select pRowID, FUpDate, ISNULL(BuyerComment,'') As BuyerComment, ISNULL(CompanyComment,'') As CompanyComment, ef.NextFollowUpDt, " & _
                " AttachmentCount = ISNULL((Select Count(*) From Enclosures Where ContextType = '98' And ContextID = ef.pRowID),0), " & _
                " DigitalCount = ISNULL((Select Count(*) From Enclosures Where ContextType = '97' And ContextID = ef.pRowID),0), 1 As recEnable" & _
                " From EnquiryFollowUp ef Where EnquiryID = '" & Trim(strpRowID) & "'"

            ' Digitals Info
            strQry &= "               " & Chr(253) & "                " & _
                " Select ef.EnquiryID + '~' + ISNULL(ef.pRowID,'') + '~' + ISNULL(img.Title,'') As Val, img.ImageName , " & _
                " Path = '', PathToken = '', img.ContextID" & _
                " From Enclosures img " & _
                " Inner Join EnquiryFollowUp ef On ef.pRowID = img.ContextID " & _
                " Where ef.EnquiryID = '" & Trim(strpRowID) & "' And img.ContextType = '97'" & _
                " Order by img.ContextID, img.pRowID "

            DataSet = CommonFxn.GetData(strQry)
            dtDtl = DataSet.Tables(0)
            dtDigitals = DataSet.Tables(1)

            intMode = IIf(dtHdr.Rows.Count > 0, 1, 0)
            CheckMode()
            If intMode > 0 Then
                LoadCustomer(dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("MRTeam"))
                FrontObject.Add2DropDown(cboCustomer, dtHdr.Rows(0).Item("Customer"), dtHdr.Rows(0).Item("CustomerID"))
                FrontObject.FillDropDown(cboMRTeam, Trim(dtHdr.Rows(0).Item("MR")) & "~" & Trim(dtHdr.Rows(0).Item("MRTeam")))
                FrontObject.FillDropDown(cboTeam, Trim(dtHdr.Rows(0).Item("Team")) & "~" & Trim(dtHdr.Rows(0).Item("TeamID")))

                FrontObject.FillGenDef(cboEnqSource, "580", "", "", "-- Please Select --")
                FrontObject.FindDropDown(cboEnqSource, dtHdr.Rows(0).Item("EnqSource"))

                FrontObject.FillDropDown(cboStatus, FrontObject.FillSysData("101"), 0)
                FrontObject.FindDropDown(cboStatus, dtHdr.Rows(0).Item("Status"))
                cboStatus.Enabled = dtHdr.Rows(0).Item("Status") <> 50

                strDeptID = dtHdr.Rows(0).Item("DeptID")
            End If
        End Sub

        Private Sub CheckMode()
            Dim blnClose, blnDelete As Boolean

            ' --------------------------------------------------------------------------------
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            ' --------------------------------------------------------------------------------

            ' ---- Set Header Level Buttons --------------------------------------------------
            btnSubmit.Visible = intMode > 0 AndAlso dtHdr.Rows(0).Item("Status") <> 50 AndAlso blnEdit
            btnDelete.Visible = blnDelete AndAlso intMode > 0
            btnClose.Visible = blnClose AndAlso intMode > 0
            btnGenerate.Visible = intMode < 1
            ' --------------------------------------------------------------------------------

            cboMRTeam.Visible = intMode < 1
            cboCustomer.Visible = intMode < 1
            cboTeam.Visible = intMode < 1

        End Sub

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
            DataSet = CommonFxn.GetData(strQry)

            ' --- Fill Team Combo ---------------------------------------------------
            FrontObject.FillDropDown(cboTeam, DataSet.Tables(0))
            cboTeam.Visible = cboTeam.Items.Count > 1
            ' -----------------------------------------------------------------------

            LoadCustomer("", cboMRTeam.SelectedValue)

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
            If cboTeam.Items.Count < 1 Or (cboCustomer.Items.Count < 1) Then
                strQry = "M R Team '" & cboMRTeam.SelectedItem.Text & "' is not associated with any "
                If cboTeam.Items.Count < 1 Then strQry &= "Team"
                If cboTeam.Items.Count < 1 And cboCustomer.Items.Count < 1 Then strQry &= " or "
                If cboCustomer.Items.Count < 1 Then strQry &= " Customer "
                ErrorCode2Msg(strQry)
            Else
                ErrorCode2Msg()
            End If
        End Sub

        Private Sub LoadCustomer(ByVal CustomerID As String, ByVal MRID As String)
            ' -- Load Customer & Departments ----------------------------------------
            strQry = " SELECT DISTINCT ah.pRowID as CustomerID, ah.DisplayName as CustomerName, " & _
                " ISNULL(gdDept.MainDescr,'') As DeptDescr, ISNULL(ad.pRowID,'') As DeptID " & _
                " From AssoHeader ah " & _
                " Left Join AssoDepartment ad on ad.AssoMainID = ah.AssociateTypeID And ad.AssoID = ah.pRowID " & _
                " Left Join GenMst gdDept on gdDept.GenID = '315' And gdDept.pGenRowID = ad.DeptID " & _
                " Where ah.AssociateTypeID = '01' And ah.recEnable=1 " & _
                " " & IIf(CustomerID <> "", " And ah.pRowID = '" & CustomerID & "'", "")

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~07~01")) < 1 Then
                strQry &= " AND EXISTS (SELECT ta.pRowID FROM TeamAssociate ta WHERE ta.AssoMainID = ah.AssociateTypeID " & _
                    " 				And ta.AssoID = ah.pRowID And (ta.DeptID is null Or ISNULL(ta.DeptID,'') = ad.pRowID)  " & _
                    " 				And ta.SubTeamID = '" & Trim(MRID) & "' " & _
                    " 			) "
            End If
            strQry &= " Order by CustomerName, CustomerID, DeptDescr, DeptID "
            ' -----------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtCust = DataSet.Tables(0)
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnGenerate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnGenerate.ServerClick
            Dim strCustomerID As String
            strCustomerID = "" : strDeptID = ""

            ' ============= Get Data =======================================================================
            If cboCustomer.Items.Count > 0 Then
                strCustomerID = cboCustomer.SelectedValue
            End If
            strDeptID = Trim(Request("cboDept"))

            ' ============= Save Data ======================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to database, please Contact Administrator!")
                Exit Sub
            End If

            '-------- Save Enquiry Header ----------------------------------------------
            strpRowID = CommonFxn.GenerateNewID("Enqury")

            strQry = " INSERT INTO Enqury(pRowID,LocID, MRTeam, TeamID, CustomerID, DeptID, EnquryType) " & _
                 " VALUES('" & strpRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                 " '" & cboMRTeam.SelectedValue & "','" & cboTeam.SelectedValue & "'," & _
                 " " & IIf(Trim(strCustomerID) = "", "Null", "'" & strCustomerID & "'") & ", " & _
                 " " & IIf(Trim(strDeptID) = "", "Null", "'" & strDeptID & "'") & ", " & _
                 " 0" & _
                 " )"

            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "Enqury") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate Enquiry!!")
                Exit Sub
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            ' ==============================================================================================

            ErrorCode2Msg("")
            intMode = 1
            LoadData()
        End Sub

        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnHdrDirty, blnDirty As Boolean

            ' -- Get Form Values to Datatables ---------------------------
            blnHdrDirty = GetEnquiryHeader()
            blnDirty = GetFollowUp()
            ' ------------------------------------------------------------

            ' ============= Save Data ======================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to database, please Contact Administrator!")
                Exit Sub
            End If

            If blnHdrDirty Then
                If Not SaveEnquiryHdr() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Enquiry Header!")
                    Exit Sub
                End If
            End If

            If blnDirty Then
                If Not SaveFollowUp() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Follow Up Details!")
                    Exit Sub
                End If
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            LoadData()
        End Sub

        Private Function SaveEnquiryHdr() As Boolean

            strDeptID = Trim(Request("cboDept"))

            '-------- Save Enquiry Header ----------------------------------------------
            strQry = " Update Enqury Set " & _
                 " EnquiryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("EnquiryDt"))) & ", " & _
                 " DeptID = " & IIf(Trim(strDeptID) = "", "Null", "'" & strDeptID & "'") & ", " & _
                 " EnqSource = " & IIf(Trim(Request("cboEnqSource")) = "", "Null", "'" & Trim(Request("cboEnqSource")) & "'") & ", " & _
                 " Subject = " & IIf(Trim(dtHdr.Rows(0).Item("Subject")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("Subject")), "'", "''") & "'") & ", " & _
                 " Status = '" & Request("cboStatus") & "'," & _
                 " recDt = getDate(), " & _
                 " recUser = '" & CommonFxn.User.ID & "' " & _
                 " Where pRowID = '" & strpRowID & "'"

            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "Enqury") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate Enquiry!!")
                Return False
            End If
            Return True
        End Function

        Private Function SaveFollowUp() As Boolean
            Dim sFollowUpID As String

            For i = 0 To dtDtl.Rows.Count - 1
                If Trim(dtDtl.Rows(i).Item("pRowID")) = "" Then         ' Insert
                    sFollowUpID = CommonFxn.GenerateNewID("EnquiryFollowUp")
                    strQry = "Insert into EnquiryFollowUp ( pRowID, LocID, EnquiryID, BuyerComment, CompanyComment, FUpDate, NextFollowUpDt, " & _
                        " recAddUser, recUser ) " & _
                        " Values ('" & sFollowUpID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(strpRowID) & "'," & _
                        " '" & Replace(dtDtl.Rows(i).Item("BuyerComment"), "'", "''") & "', " & _
                        " '" & Replace(dtDtl.Rows(i).Item("CompanyComment"), "'", "''") & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("FUpDate"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("NextFollowUpDt"))) & ", " & _
                        " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "'" & _
                        " ) "
                    If CommonFxn.ExecuteQuery(strQry, sFollowUpID, "Insertion of Enquiry Follow Up", "EnquiryFollowUp") < 0 Then Return False

                ElseIf Val(dtDtl.Rows(i).Item("recEnable")) = 1 Then    ' Update
                    strQry = " Update EnquiryFollowUp Set " & _
                        " BuyerComment = '" & Replace(dtDtl.Rows(i).Item("BuyerComment"), "'", "''") & "'," & _
                        " CompanyComment = '" & Replace(dtDtl.Rows(i).Item("CompanyComment"), "'", "''") & "'," & _
                        " FUpDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("FUpDate"))) & ", " & _
                        " NextFollowUpDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("NextFollowUpDt"))) & ", " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & Trim(dtDtl.Rows(i).Item("pRowID")) & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Enquiry FollowUp Record", "EnquiryFollowUp") < 0 Then Return False
                Else                                                    ' Delete
                    strQry = " Delete EnquiryFollowUp Where pRowID = '" & Trim(dtDtl.Rows(i).Item("pRowID")) & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Enquiry FollowUp Record", "EnquiryFollowUp") < 0 Then Return False
                End If
            Next
            Return True
        End Function

        Private Function GetFollowUp() As Boolean
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim i As Integer
            Dim blnDtlDirty As Boolean

            'Updating the DataTable
            strTemp = Trim(Request("hdFollowUp_Save"))
            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")
            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "|")
                If arrVal.Length < 6 Then ReDim Preserve arrVal(5)
                dr = dtDtl.Select("pRowID = '" & arrVal(0) & "'")
                If dr.Length = 0 Then
                    Ndr = dtDtl.NewRow()

                    Ndr("pRowID") = ""
                    Ndr("FUpDate") = IIf(Trim(arrVal(1)) = "", DBNull.Value, Trim(arrVal(1)))
                    Ndr("BuyerComment") = Trim(arrVal(2))
                    Ndr("CompanyComment") = Trim(arrVal(3))
                    Ndr("recEnable") = 1
                    Ndr("NextFollowUpDt") = IIf(Trim(arrVal(5)) = "", DBNull.Value, Trim(arrVal(5)))

                    dtDtl.Rows.Add(Ndr)
                    blnDtlDirty = True
                Else
                    dr(0).Item("FUpDate") = IIf(Trim(arrVal(1)) = "", DBNull.Value, Trim(arrVal(1)))
                    dr(0).Item("BuyerComment") = Trim(arrVal(2))
                    dr(0).Item("CompanyComment") = Trim(arrVal(3))
                    dr(0).Item("recEnable") = Val(arrVal(4))
                    dr(0).Item("NextFollowUpDt") = IIf(Trim(arrVal(5)) = "", DBNull.Value, Trim(arrVal(5)))
                    blnDtlDirty = True
                End If
            Next
            Return blnDtlDirty
        End Function

        Private Function GetEnquiryHeader() As Boolean
            Dim blnDirty As Boolean
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "EnquiryDt", Trim(Request("txtEnquiryDate")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DeptID", Trim(Request("cboDept")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "EnqSource", Trim(Request("cboEnqSource")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Status", Trim(Request("cboStatus")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Subject", Trim(Request("txtSubject")), blnDirty, "C")
            Return blnDirty
        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = IIf(Trim(str0ErrCode) = "", False, True)
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Delete "
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            ErrorCode2Msg("")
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
            sbScript.Append(" InitJS('ENQUIRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ---------------------------------------------------------------------- 

            If intMode > 0 Then sbScript.Append(BuildClientSideScript_AddFollowUp() & vbNewLine)

            ' ----- Digitals -------------------------------------------------------
            If Not dtDigitals Is Nothing Then
                Dim sVal As String = ""
                For i = 0 To dtDigitals.Rows.Count - 1
                    sVal &= IIf(Trim(sVal) <> "", "|!", "") & i & "~" & FrontObject.FixJSText(Trim(dtDigitals.Rows(i).Item("Val"))) & "~"
                    sVal &= Replace(IIf(Trim(dtDigitals.Rows(i).Item("Path")) <> "", Trim(dtDigitals.Rows(i).Item("Path")), CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, "") & "Enquiry\FollowUpImages\") & _
                        Trim(dtDigitals.Rows(i).Item("ImageName")), "\", "\\") & "~" & Trim(dtDigitals.Rows(i).Item("PathToken")) & "~" & Trim(dtDigitals.Rows(i).Item("ImageName"))
                Next
                sbScript.Append("FollowUp_ImgArray = '" & sVal & "'" & vbNewLine)
                sbScript.Append("FollowUp_ImgArray = FollowUp_ImgArray.split('|!');" & vbNewLine)
            End If
            ' ----------------------------------------------------------------------

            sbScript.Append("	_gsC1Win = '" & IIf(CBool(CommonFxn.User.ScreenType) AndAlso Trim(CommonFxn.User.Browser = "Safari"), "", c1WinControl.ClientID) & "'; " & vbNewLine)
            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

        Protected Function BuildClientSideScript_AddFollowUp() As String

            Dim strSomeScript, strPRowID, strAssoID, strAssoName, strEffectiveDate, strRate As String

            strSomeScript = "" : strPRowID = "" : strAssoID = "" : strEffectiveDate = "" : strRate = "" : strAssoName = ""

            '' ---------- Initialize JS --------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("EnquiryFollowUpJS", "Scripts/EnquiryFollowUp.js")
            '' ---------------------------------------------------------------------------------------------

            strSomeScript &= "FollowUp_setVars('" & strOptionID & "', " & CommonFxn.User.ScreenType & ", " & CommonFxn.User.ContactType & ",'" & CommonFxn.User.ID & "'); " & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '------ Upload Multiple Image(s) ----------------------------------------
            strSomeScript &= " function Upload_FollowUpImages(FollowUpID) { " & vbNewLine
            strSomeScript &= "    jsShowUploadExpress('89', FollowUpID, '" & FrontObject.FixURL("", False) & "','" & strOptionID & "', 'btnSubmit', 'center~center');" & vbNewLine
            strSomeScript &= " }" & vbNewLine
            ' -----------------------------------------------------------------------

            ' ----- Add Follow Up List ----------------------------------------------
            strSomeScript &= "var imgArray = []; var arrIndex = 0;" & vbNewLine
            If dtDtl.Rows.Count > 0 Then
                Dim dr() As DataRow
                Dim sVal As String = ""
                For i = 0 To dtDtl.Rows.Count - 1

                    ' ----- Digitals -------------------------------------------------------
                    dr = dtDigitals.Select("ContextID = '" & Trim(dtDtl.Rows(i).Item("pRowID")) & "'")
                    sVal = ""
                    If Not dr Is Nothing Then
                        For j = 0 To dr.Length - 1
                            sVal &= IIf(Trim(sVal) <> "", "|!", "") & j & "~" & FrontObject.FixJSText(Trim(dr(j).Item("Val"))) & "~"
                            sVal &= Replace(IIf(Trim(dr(j).Item("Path")) <> "", Trim(dr(j).Item("Path")), CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, "") & "Enclousers\") & _
                                Trim(dr(j).Item("ImageName")), "\", "\\") & "~" & Trim(dr(j).Item("PathToken")) & "~" & Trim(dr(j).Item("ImageName"))
                        Next
                        strSomeScript &= "imgArray.push('" & sVal & "');" & vbNewLine
                    End If
                    ' ----------------------------------------------------------------------

                    strSomeScript &= "FollowUp_addItem(" & _
                        "'" & Trim(dtDtl.Rows(i).Item("pRowID")) & "'," & _
                        "'" & FrontObject.FixJSText(Trim(dtDtl.Rows(i).Item("BuyerComment"))) & "'," & _
                        "'" & FrontObject.FixJSText(Trim(dtDtl.Rows(i).Item("CompanyComment"))) & "'," & _
                        " " & Val(dtDtl.Rows(i).Item("AttachmentCount")) & "," & _
                        " " & Val(dtDtl.Rows(i).Item("DigitalCount")) & "," & _
                        "'" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("FUpDate")) & "'," & _
                        "'" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(i).Item("NextFollowUpDt")) & "'" & _
                        "); " & vbNewLine
                Next
            Else
                strSomeScript &= "FollowUp_AddNewRow();"
            End If
            ' -----------------------------------------------------------------------
            Return strSomeScript
        End Function
#End Region
    End Class

End Namespace
