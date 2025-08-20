Namespace BuyerEaseBH

    Partial Class POAddEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtCompany, dtDtl, dtSize, dtItemDtl, dtTnAMst, dtPOTnA, dtEnclosure, dtItemHdr, _
             dtMR As DataTable
        Public dtCust As DataTable
        Public dr(), drSz(), drSzVal(), Ndr As DataRow
        Public drTemp() As DataRow
        Public strVPOID, strVPOCaptionMainID, strVPOTypesDescr, strVenderName As String
        Public strOptionID, strpRowID, strRemoveStatus, strQry, strCommunityID As String
        Public strCommDescr, strPOTypeID, strPOTypeDescr, strPOEncl, strAuditLog As String
        Public intCompanyCount, intDtFormat, intMode, intButton, intCloseMe, strMasterPageID As Integer
        Public blnItemDirty, blnShowCompany, blnShowPOCatg, blnShowCustomer, blnShowVendor As Boolean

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
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))

            strVPOID = Trim(Request("VPOID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))
            strVPOCaptionMainID = Trim(Request("VPOMainID"))
            intMode = 1
            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            'Caption Start
            strVenderName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~02")
            strVPOTypesDescr = "Adding " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~01")
            btnSubmit.Value = "Generate " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~01")
            'Caption End

            If CommonFxn.User.ContactType > 0 Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                Exit Sub
            End If

            intCompanyCount = Val(FrontObject.RetrieveInfo("AssoHeader", "AssociateTypeID = '91'", "Count(*)"))
            blnShowCompany = intCompanyCount > 1
            blnShowVendor = blnShowCompany

            If Not IsPostBack Then
                LoadCompany()
            End If

            btnSubmit.Attributes.Add("onclick", "return CallSubmitButton()")
            Me.Title = strVPOTypesDescr
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Sub LoadCompany()

            FrontObject.FillCompany(cboCompany)
            cboCompany.Visible = cboCompany.Items.Count > 1
        End Sub
        
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim strCustomerID, strVendorID, strCompanyID, strDeptID, strBuyerID, strForwarderID, strStatus, strLocID As String
            strCustomerID = "" : strVendorID = "" : strCompanyID = "" : strDeptID = "" : strBuyerID = "" : strForwarderID = ""

            strLocID = CommonFxn.ApplicationValues.Item("Location")
            ' ============= Get Data =======================================================================
            If blnShowCompany And cboCompany.Items.Count > 0 Then
                strCompanyID = cboCompany.SelectedValue
            End If

       
            strVendorID = IIf(blnShowVendor, Trim(Request("hdVendorID")), strCompanyID)


          
         

         

            '-------- Set Status --------------------------------------------------
            strStatus = "00"
            'If Not CheckPOStatus() Then
            '    strStatus = Format(CommonFxn.DivMod(Now().Day, 3) * 10, "00")
            'ElseIf Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~06")) > 0 Then
            '    strQry = FrontObject.RetrieveInfo("SubTeamHdr", "pRowID = '" & cboCompany.SelectedValue & "'", "AutoApprovePO")
            '    If Val(strQry) < 1 Then
            '        strStatus = Format(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~06")), "00")
            '    End If
            'End If
            ' ---------------------------------------------------------------------

            ' ============= Save Data ======================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to database, please Contact Administrator!")
                Exit Sub
            End If

            '-------- Save PO Header ----------------------------------------------
            strpRowID = CommonFxn.GenerateNewID("PO_VendorHdr")

            strQry = " Insert into PO_VendorHdr (pRowID, LocID, CommunityID, VPOTypeID, VPODate , CompanyID, VendorID, " & _
                     " Status, recEnable, recUser, recDt,CancelID,CancelReason,IIVPONo,DelvPlace,VPOSrNo,VPORemark,recDirty,recAddUser,recAddDt,VendorContact) " & _
                " Values('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '', '" & strVPOID & "', getDate(),'" & strCompanyID & "', '" & strVendorID & "', '" & strStatus & "' ,1, '" & CommonFxn.User.ID & "', getDate(),'','','','',0,'',1,'" & CommonFxn.User.ID & "',getDate(),'')"
        

         
            '---------------------------------------------------------------------
            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "PO_VendorHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate Purchase Order!!")
                Exit Sub
            End If
            '---------------------------------------------------------------------
        

            If Not IsPostBack Then

            End If


            CommonFxn.ExecuteQuery("Commit Tran")



            ErrorCode2Msg("")
            intCloseMe = 1
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = IIf(Trim(str0ErrCode) = "", False, True)
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
        Private Function CheckPOStatus() As Boolean
            If Trim(CommonFxn.GetCaptionValue(43)) = "" Then Return True
            If DateDiff(DateInterval.Day, CDate("1-Jan-2000"), CDate(CommonFxn.GetCaptionValue(43))) < 0 Then Return True
            If DateDiff(DateInterval.Day, CDate(CommonFxn.GetCaptionValue(43)), Now()) < 0 Then Return True
            Return False
        End Function
        
        
        
        
        

        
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
            sbScript.Append(" InitJS('POADDENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
