Namespace BuyerEaseBH

    Partial Class MailingListMapping
        Inherits System.Web.UI.Page
#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As DataSet
        Public dtHdr As DataTable

        Public strOptionID, strMailingListID, strParseFile As String
        Public intNoOfColumns, intSuccess As Integer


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

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strMailingListID = Trim(Request("MailingListID"))
            strParseFile = Trim(Request("ParseFile"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intNoOfColumns = 0

            If Trim(strParseFile) = "" Then Response.Redirect(CommonFxn.GErrorPage)
            If Not LoadMailingListDetails() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()
            If Not Page.IsPostBack Then
                btnParse_ServerClick(sender, e)
            End If

            btnUpdate.Attributes.Add("onclick", "return callSubmit()")
            Me.Title = "Mailing List - Mapping"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadMailingListDetails() As Boolean
            Dim strSql As String

            ' ==== Get Mailing List Details =======================================
            ' Load Header
            strSql = "Select ml.pRowID, ml.MailingListName, ml.MailingListSource, " & _
                " ISNULL((Select Count(*) From CampaignMailingListDtl mlD Where mlD.MailingListID = ml.pRowID),0) As NoOfContacts, " & _
                " 0 As FieldDelimiter, Convert(char(1),'') As FieldDelimiterChar, " & _
                " 0 As HeaderRow, 0 As AppendRow " & _
                " From CampaignMailingListHdr ml " & _
                " Where ml.pRowID = '" & strMailingListID & "' "
            Dataset = CommonFxn.GetData(strSql)
            dtHdr = Dataset.Tables(0)

            If dtHdr.Rows.Count < 1 Then Return False
            If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") Then Return False
            ' ======================================================================

            ' ==== Load Combo =====================================================
            If Not Page.IsPostBack Then
                FrontObject.Add2DropDown(cboFieldDelimiter, "Tab", "0")
                FrontObject.Add2DropDown(cboFieldDelimiter, "Comma", "1")
                FrontObject.Add2DropDown(cboFieldDelimiter, "Semicolon", "2")
                FrontObject.Add2DropDown(cboFieldDelimiter, "Colon", "3")
                FrontObject.Add2DropDown(cboFieldDelimiter, "Other", "9")
                cboFieldDelimiter.SelectedIndex = IIf(dtHdr.Rows(0).Item("FieldDelimiter") = 1, 1, 0)
            End If
            ' ======================================================================

            Return True
        End Function
        Private Sub GetFormValues()
            dtHdr.Rows(0).Item("FieldDelimiter") = Val(cboFieldDelimiter.SelectedValue)
            dtHdr.Rows(0).Item("FieldDelimiterChar") = Trim(Request("txtFieldDelimiterChar"))
            dtHdr.Rows(0).Item("HeaderRow") = Val(Request("hdHeaderRow"))
            dtHdr.Rows(0).Item("AppendRow") = Val(Request("hdAppendRow"))
        End Sub
        Private Function GetFieldDelimiter(ByVal dRow As DataRow) As String
            Select Case dRow.Item("FieldDelimiter")
                Case 0              ' Tab
                    GetFieldDelimiter = vbTab
                Case 1              ' Comma
                    GetFieldDelimiter = ","
                Case 2              ' Semicolon
                    GetFieldDelimiter = ";"
                Case 3              ' Colon
                    GetFieldDelimiter = ":"
                Case Else
                    GetFieldDelimiter = dRow.Item("FieldDelimiterChar")
            End Select
        End Function
#End Region

#Region " Parse Data "
        Protected Sub btnParse_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnParse.ServerClick

            ' ------ Get Form Values -------------------------------------
            GetFormValues()
            ' ------------------------------------------------------------

            Dim strFile, strLine, strFieldDelimiterChar, strLineArray() As String
            ' ------ Read First Line -------------------------------------
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & strParseFile
            Dim sr As System.IO.StreamReader = System.IO.File.OpenText(strFile)
            strLine = sr.ReadLine()
            sr.Close()
            If IsNothing(strLine) Then strLine = ""
            ' ------------------------------------------------------------

            ' ------ Field Delimiter Charter -----------------------------
            strFieldDelimiterChar = GetFieldDelimiter(dtHdr.Rows(0))
            ' ------------------------------------------------------------

            ' ------ Split Line ------------------------------------------
            strLineArray = strLine.Split(strFieldDelimiterChar)
            intNoOfColumns = strLineArray.Length
            If intNoOfColumns < 0 Then
                ErrorCode2Msg("No Columns available to MAP")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            Dim intLoop As Integer
            Dim strComboValue As String
            ' ------ Build Combo String ----------------------------------
            strComboValue = "[Not Selected]~0"
            For intLoop = 0 To intNoOfColumns - 1
                strComboValue &= "|" _
                & IIf(dtHdr.Rows(0).Item("HeaderRow") = 0, strLineArray(intLoop), "Column " & FrontObject.GetCharSequence(intLoop + 1)) _
                & "~" & (intLoop + 1)
            Next
            ' ------------------------------------------------------------

            ' ------ Fill Combo ------------------------------------------
            FrontObject.FillDropDown(cboName, strComboValue)
            FrontObject.FillDropDown(cboCompany, strComboValue)
            FrontObject.FillDropDown(cboEmail, strComboValue)
            FrontObject.FillDropDown(cboPhone, strComboValue)
            FrontObject.FillDropDown(cboMobile, strComboValue)
            FrontObject.FillDropDown(cboFax, strComboValue)
            FrontObject.FillDropDown(cboAddress, strComboValue)
            FrontObject.FillDropDown(cboDescription, strComboValue)
            ' ------------------------------------------------------------
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strFile, strLine, strFieldDelimiterChar As String
            Dim intSuccessCount, intTotalCount As Integer

            ' ------ Get Form Values -------------------------------------
            GetFormValues()
            ' ------------------------------------------------------------

            ' ------ Field Delimiter Charter -----------------------------
            strFieldDelimiterChar = GetFieldDelimiter(dtHdr.Rows(0))
            ' ------------------------------------------------------------

            ' ------ Clear Contact List ----------------------------------
            If dtHdr.Rows(0).Item("AppendRow") = 1 Then     ' Overwrite
                CommonFxn.ExecuteQuery("Delete CampaignMailingListDtl Where MailingListID = '" & strMailingListID & "'")
            End If
            ' ------------------------------------------------------------

            ' ====== Parse File =======================================================================================
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & strParseFile

            ' Open File
            Dim sr As System.IO.StreamReader = System.IO.File.OpenText(strFile)

            ' ------ Parse Header Row ------------------------------------
            If dtHdr.Rows(0).Item("HeaderRow") = 0 Then     ' Overwrite
                strLine = sr.ReadLine()
            End If
            ' ------------------------------------------------------------

            ' ------ Scan File -------------------------------------------
            intSuccessCount = 0 : intTotalCount = 0
            Do
                strLine = sr.ReadLine()
                If ProcessOneContact(strLine, strFieldDelimiterChar) Then intSuccessCount += 1
                If Not IsNothing(strLine) Then intTotalCount += 1
            Loop Until IsNothing(strLine)
            ' ------------------------------------------------------------

            ' Close File
            sr.Close()
            ' =========================================================================================================

            LoadMailingListDetails()
            ErrorCode2Msg(Format(intSuccessCount, "##,##0") & " of " & Format(intTotalCount, "##,##0") & " successfully imported")
            intSuccess = 1
        End Sub
        Public Function ProcessOneContact(ByVal str0Line As String, ByVal str0FieldDelimiterChar As String) As Boolean
            Dim strQry, strLineArray(), strNewID As String

            If IsNothing(str0Line) Then Return False

            strLineArray = str0Line.Split(str0FieldDelimiterChar)
            If strLineArray.Length < intNoOfColumns Then ReDim Preserve strLineArray(intNoOfColumns - 1)
            If Trim(strLineArray(0)) = "" Then Return False
            ' ------------------------------------------------------------

            ' --- Update Contact Details ---------------------------------
            Dim strName, strCompanyName, strEmail, strPhone, strMobile, strFax, strAddress, strKeywords As String
            strName = GetStringToSave(Val(cboName.SelectedValue) - 1, strLineArray, 100)
            strCompanyName = GetStringToSave(Val(cboCompany.SelectedValue) - 1, strLineArray, 100)
            strEmail = GetStringToSave(Val(cboEmail.SelectedValue) - 1, strLineArray, 100)
            strPhone = GetStringToSave(Val(cboPhone.SelectedValue) - 1, strLineArray, 50)
            strMobile = GetStringToSave(Val(cboMobile.SelectedValue) - 1, strLineArray, 50)
            strFax = GetStringToSave(Val(cboFax.SelectedValue) - 1, strLineArray, 50)
            strAddress = GetStringToSave(Val(cboAddress.SelectedValue) - 1, strLineArray, 500)
            strKeywords = GetStringToSave(Val(cboDescription.SelectedValue) - 1, strLineArray, 500)
            If Trim(strName) = "" And Trim(strCompanyName) = "" And Trim(strEmail) = "" _
                    And Trim(strPhone) = "" And Trim(strMobile) = "" And Trim(strFax) = "" _
                    And Trim(strAddress) = "" And Trim(strKeywords) = "" Then Return False
            ' ------------------------------------------------------------

            ' --- Update Contact Details ---------------------------------
            strNewID = CommonFxn.GenerateNewID("CampaignMailingListDtl")
            strQry = "Insert into CampaignMailingListDtl (pRowID, LocID, MailingListID, " & _
                " DisplayName, CompanyName, EmailID, Phone, Mobile, Fax, Address, Keywords, recEnable, recDirty, recUser, recAddUser) " & _
                " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strMailingListID & "', " & _
                " '" & strName & "', '" & strCompanyName & "', '" & strEmail & "', " & _
                " '" & strPhone & "', '" & strMobile & "', '" & strFax & "', " & _
                " '" & strAddress & "', '" & strKeywords & "', " & _
                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' ------------------------------------------------------------

            Return True
        End Function
        Private Function GetStringToSave(ByVal intIndex As Integer, ByVal strArr() As String, ByVal intFldWidth As Integer) As String
            If intIndex >= 0 And intIndex < strArr.Length - 1 Then
                GetStringToSave = Trim(strArr(intIndex))
                If Left(GetStringToSave, 1) = Chr(34) Then GetStringToSave = Mid(GetStringToSave, 2, GetStringToSave.Length - 1)
                If Right(GetStringToSave, 1) = Chr(34) Then GetStringToSave = Mid(GetStringToSave, 1, GetStringToSave.Length - 1)
                GetStringToSave = Replace(Left(GetStringToSave, intFldWidth), "'", "''")
                If Trim(UCase(GetStringToSave)) = "NULL" Then GetStringToSave = ""
            Else
                GetStringToSave = ""
            End If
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
            sbScript.Append(" InitJS('MAILINGLISTMAPPING', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
