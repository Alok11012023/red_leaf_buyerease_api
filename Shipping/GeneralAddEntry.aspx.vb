Namespace BuyerEaseBH

    Partial Class GeneralAddEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public ds As DataSet
        Public IsVPOApprovalEnabled, IsAutoInvoice As Boolean
        Public strOptionID, strInvID, strInvNo, strInvDt, strtempInvNo, strInvDes, strCompanyID, strVendorInv As String
        Public intDtFormat, intPOTypeID, intSaveSuccess, intAutoInvoice As Integer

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



#Region " Form Load "


        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(GeneralAddEntry))

            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            strOptionID = Trim(Request("OptionID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1) ''For DateFormat
            strInvDt = CommonFxn.DateCheck.DateToString(Now()) 'For Current Date
            IsAutoInvoice = CommonFxn.CodeGenerationLogic.IsFeedable("70") ''false_NonFeedable ~ true Feedable

            If Not IsPostBack Then If Not LoadCommonObject() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError)) '' For Fill Company
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError)) '' For Check UserRights
           
            ErrorCode2Msg()
            Me.Title = "General Invoice Details"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Data Load Tables "

        Private Function LoadCommonObject() As Boolean
            If Not IsPostBack Then
                FrontObject.FillCompany(cboCompany)
            End If
            Return True
        End Function

        Private Function LoadDataTables(Optional ByVal SetCombos As Boolean = False) As Boolean
            ' -- Check Rights ---------------------------------------------------------------
            If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            ' -------------------------------------------------------------------------------
            Return True
        End Function

#End Region


#Region " Save Data "

        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim strQry As String
            Dim dtPO As DataTable

            ' ============== Get Values ============================================================================
            ' -- Get Form Values to Datatables ----------------------------------------------
            strInvNo = Trim(Request("txtInvNo"))
            strInvDt = Trim(Request("txtInvDate"))
            strInvDes = Trim(Request("txtInvDes"))
            strVendorInv = Trim(Request("txtVendorInvoiceNo"))
            If cboCompany.Items.Count > 0 Then
                strCompanyID = cboCompany.SelectedValue
            End If
            '' strtempInvNo = Trim(Request("txttempInvNo"))

            '-- Server side Validation -----------------------------------------------------
            If IsAutoInvoice Then
                strQry = " Select pRowID From VpoInvoiceHdr " & _
                    " Where InvoiceNo = '" & Replace(strInvNo, "'", "''") & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Duplicate Invoice No. " & strInvNo & "!")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------------
            ' ============== Save Values ===========================================================================
            ' -- Save Invoice ---------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            strInvID = CommonFxn.GenerateNewID("VpoInvoiceHdr")
            ''  If Trim(strInvNo) = "" Then strInvNo = FrontObject.removeZeros(strInvID, 3)
            strQry = " Insert into VpoInvoiceHdr ( pRowID, LocID, AssoType, InvoiceNo, InvoiceDescription, InvoiceDate, " & _
                " CompanyID, tempInvoiceNo, VendorInvoiceNo, VPOID, OrderType," & _
                " recEnable, recDirty, recAddUser, recAddDt, recUser, recDt, Status) " & _
                " Values ('" & strInvID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " 0, '" & strInvNo & "', '" & strInvDes & "' ,'" & strInvDt & "', '" & strCompanyID & "','" & FrontObject.removeZeros(strInvID, 3) & "','" & strVendorInv & "', '', ''," & _
                " 1, 1, '" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getDate(), " & _
                " '00' ) "
            If CommonFxn.ExecuteQuery(strQry, strInvID, "Insertion", "VpoInvoiceHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate Invoice Header!!")
                strInvID = ""
                Exit Sub
            End If
            CommonFxn.ExecuteQuery("Commit Tran")


            If intAutoInvoice < 1 Then
                CommonFxn.CodeGenerationLogic.GenerateNumber("70", strInvID)
            End If


            ' ======================================================================================================
            intSaveSuccess = 1
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub


#End Region

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.GeneralAddEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------


            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('GENERALADDENTRY', GeneralAddEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            


            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub


    End Class

End Namespace
