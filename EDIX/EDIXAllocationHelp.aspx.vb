Namespace BuyerEaseBH

    Partial Class EDIXAllocationHelp
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public strOptionID, strIDs, strQry, strCaptionConfigPrefix, sDataType, sbAddScript, sC1Win, sReturnField, sPostActionButton As String
        Public intDtFormat, iDataType As Integer
        Public blnShowCompany, IsPOApprovalEnabled, blnGeneratePOTnA, blnEditVendor As Boolean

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
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIXAllocationHelp))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strIDs = Trim(Request("RowIDs"))
            iDataType = Val(Request("DataType"))                        ' 0 - PO | 1 - SMS

            sC1Win = Trim(Request("__gsC1Win"))
            sReturnField = Trim(Request("ReturnField"))
            sPostActionButton = Trim(Request("PostActionButton"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") Or strIDs = "" Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            strCaptionConfigPrefix = IIf(iDataType < 1, "76~21~", "76~13~")
            sDataType = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "01"))
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

            If iDataType < 1 Then
                blnGeneratePOTnA = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~55")) < 1                 ' 0~Generate|1~Not Generate
                blnShowCompany = Val(FrontObject.RetrieveInfo("AssoHeader", "AssociateTypeID = '91'", "Count(*)")) > 1
                blnEditVendor = False
            Else
                blnGeneratePOTnA = True : blnShowCompany = False
                blnEditVendor = CommonFxn.GetOption("301006012")
            End If

            If Not Page.IsPostBack Then
                FillData_MR()
                cboMR_SelectedIndexChanged(cboMRTeam, New EventArgs())
                FillData_ProductionRoute()
                If iDataType < 1 Then
                    FrontObject.FillGenDef(cboPOLevel, "350", "", "", "[Not Selected]", "pGenRowID")
                    cboPOLevel.SelectedIndex = 0
                End If
                If blnEditVendor Then
                    FillData_Vendor()
                    imgVendorHelp.Attributes.Add("onclick", "OpenHelp('960','" & hdVendor.ClientID & "', '" & hdVendorID.ClientID & "')")
                    imgVendorHelp.Src = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif"
                End If
            End If

            ' --- Set Redio List -----------------------------------------------
            If iDataType < 1 Then
                strQry = "Open~0|On Hold~20|Close~65|Cancel~50" & IIf(IsPOApprovalEnabled, "|Approve~70", "")
            Else : strQry = "Open~0|Approve / Archiev~20|Drop / Cancel~65"
            End If

            FrontObject.FillRadioList(rdlStatus, strQry, "javascript:SetRadioLabel(this, document.getElementById('" & hdStatus.ClientID & "'));")

            If Val(hdStatus.Value) > 0 Then
                rdlStatus.SelectedValue = hdStatus.Value
            Else : rdlStatus.SelectedIndex = 0
            End If
            ' ------------------------------------------------------------------


            btnSubmit.Attributes.Add("onclick", "return CallSubmit()")
            ' --- Set Form Caption ---------------------------------------------
            ltlFormCaption.Text = sDataType + " Allocation"
            Me.Title = ltlFormCaption.Text
            btnSubmit.Value = ltlFormCaption.Text
            ErrorCode2Msg()
            ' ------------------------------------------------------------------
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender

            FrontObject.SetDropdownListOrLiteral(cboMRTeam, ltlMRTeam)
            FrontObject.SetDropdownListOrLiteral(cboTeam, ltlTeam)
            FrontObject.SetDropdownListOrLiteral(cboCompany, ltlCompany)

            FrontObject.SetDropdownListOrLiteral(cboQR, ltlQR)
            FrontObject.SetDropdownListOrLiteral(cboLR, ltlLR)
            FrontObject.SetDropdownListOrLiteral(cboQPA, ltlQPA)
            FrontObject.SetDropdownListOrLiteral(cboMSD, ltlMSD)
            FrontObject.SetDropdownListOrLiteral(cboTest, ltlTest)
            FrontObject.SetDropdownListOrLiteral(cboProductionRoute, ltlProductionRoute)
            FrontObject.SetDropdownListOrLiteral(cboPOLevel, ltlPOLevel)

            trTeam.Visible = cboMRTeam.Items.Count > 0
            trCompany.Visible = blnShowCompany AndAlso cboMRTeam.Items.Count > 0

            trQR.Visible = cboTeam.Items.Count > 0
            trLR.Visible = cboTeam.Items.Count > 0
            trQPA.Visible = cboTeam.Items.Count > 0
            trMSD.Visible = cboTeam.Items.Count > 0 AndAlso iDataType < 1
            trTest.Visible = cboTest.Items.Count > 0 AndAlso iDataType < 1

            trVendor.Visible = blnEditVendor AndAlso cboTeam.Items.Count > 0

            trProductionRoute.Visible = cboTeam.Items.Count > 0 AndAlso cboProductionRoute.Items.Count > 2
            trPOLevel.Visible = cboTeam.Items.Count > 0 AndAlso cboPOLevel.Items.Count > 1 AndAlso iDataType < 1
            trStatus.Visible = cboTeam.Items.Count > 0

            trSubmit.Visible = cboTeam.Items.Count > 0

            trErrorMsg.Visible = lblErrorMsg.Visible
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data"
#Region " Team Structure "
        Private Sub FillData_MR()
            If Page.IsPostBack Then Exit Sub

            strQry = "EXEC Team_LoadSubTeamList @UserID='" & Trim(CommonFxn.User.ID) & "', @UserType='01'"
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count < 1 Then Exit Sub

            FrontObject.FillDropDown(cboMRTeam, Dataset.Tables(0))
            cboMRTeam.Visible = cboMRTeam.Items.Count > 1
            If cboMRTeam.Items.Count > 0 Then cboMRTeam.SelectedIndex = 0
        End Sub
        Private Sub cboMR_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboMRTeam.SelectedIndexChanged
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
            Dataset = CommonFxn.GetData(strQry)
            FrontObject.FillDropDown(cboTeam, Dataset.Tables(0))
            cboTeam.Visible = cboTeam.Items.Count > 1
            ' -----------------------------------------------------------------------

            ' --- Fill Company Combo ------------------------------------------------
            If blnShowCompany Then
                FrontObject.FillCompanyAsAssociated(cboCompany, Trim(cboMRTeam.SelectedValue))
                cboCompany.Visible = cboCompany.Items.Count > 1
            End If
            ' -----------------------------------------------------------------------

            cboTeam_SelectedIndexChanged(cboTeam, New EventArgs())
        End Sub
        Private Sub cboTeam_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboTeam.SelectedIndexChanged
            strQry = ""

            ' -- Check If MR is Selected --------------------------------------------
            If cboTeam.Items.Count > 0 Then strQry = Trim(cboTeam.SelectedValue)
            If Trim(strQry) = "" Then
                ErrorCode2Msg("MR Team '" & cboMRTeam.SelectedItem.Text & "' is not associated with any Team.")
                Exit Sub
            End If
            ' -----------------------------------------------------------------------

            ' -- Load Sub Teams -----------------------------------------------------
            strQry = " Select td.SubTeamID, sh.UserName, sh.UserType " & _
                " From TeamDtl td " & _
                " Inner Join SubTeamHeader sh on sh.pRowID = td.SubTeamID AND sh.recEnable = 1 " & _
                " Where td.TeamHdrID = '" & cboTeam.SelectedValue & "' AND Convert(int,sh.UserType) in (2,3,4,12,21) " & _
                " ORDER BY sh.UserType, sh.UserName "
            Dataset = CommonFxn.GetData(strQry)
            ' -----------------------------------------------------------------------

            Dim dtTemp As DataTable

            ' -- Fill Sub Teams - 03 ------------------------------------------------
            dtTemp = New DataView(Dataset.Tables(0), "UserType = '03'", "UserName", DataViewRowState.CurrentRows).ToTable()
            FrontObject.FillDropDown(cboQR, dtTemp)
            cboQR.Visible = cboQR.Items.Count > 1
            ' -----------------------------------------------------------------------

            ' -- Fill Sub Teams - 02 ------------------------------------------------
            dtTemp = New DataView(Dataset.Tables(0), "UserType = '02'", "UserName", DataViewRowState.CurrentRows).ToTable()
            FrontObject.FillDropDown(cboLR, dtTemp)
            cboLR.Visible = cboLR.Items.Count > 1
            ' -----------------------------------------------------------------------

            ' -- Fill Sub Teams - 04 ------------------------------------------------
            dtTemp = New DataView(Dataset.Tables(0), "UserType = '04'", "UserName", DataViewRowState.CurrentRows).ToTable()
            FrontObject.FillDropDown(cboQPA, dtTemp)
            cboQPA.Visible = cboQPA.Items.Count > 1
            ' -----------------------------------------------------------------------

            ' -- Fill Sub Teams - 12 ------------------------------------------------
            If iDataType < 1 Then
                dtTemp = New DataView(Dataset.Tables(0), "UserType = '12'", "UserName", DataViewRowState.CurrentRows).ToTable()
                FrontObject.FillDropDown(cboMSD, dtTemp)
                cboMSD.Visible = cboMSD.Items.Count > 1
            End If
            ' -----------------------------------------------------------------------

            ' -- Fill Sub Teams - 21 ------------------------------------------------
            If iDataType < 1 Then
                dtTemp = New DataView(Dataset.Tables(0), "UserType = '21'", "UserName", DataViewRowState.CurrentRows).ToTable()
                FrontObject.FillDropDown(cboTest, dtTemp)
                cboTest.Visible = cboTest.Items.Count > 1
            End If
            ' -----------------------------------------------------------------------

        End Sub
#End Region
        Private Sub FillData_ProductionRoute()
            If Page.IsPostBack Then Exit Sub

            ' ------ Fill Combo -----------------------------------------
            strQry = " SELECT CONVERT(char(10),'') As TnAID, CONVERT(varchar(100),'[Use Default]') As TnADescr, 0 As recType " & _
                " UNION " & _
                " SELECT TnA.pRowID As TnAID, TnA.ProdRoute As TnADescr, 1 As recType " & _
                " FROM TnAMasterRoute TnA " & _
                " WHERE CONVERT(int,TnA.ActivityCalendarType) = " & IIf(iDataType < 1, 0, 10) & " " & _
                "       AND TnA.recEnable = 1 " & _
                " ORDER BY recType, TnADescr "
            Dataset = CommonFxn.GetData(strQry)
            If Not IsNothing(Dataset) AndAlso Dataset.Tables(0).Rows.Count > 0 Then
                FrontObject.FillDropDown(cboProductionRoute, Dataset.Tables(0))
                cboProductionRoute.SelectedIndex = 0
            End If
            ' -----------------------------------------------------------
        End Sub
        Private Sub FillData_Vendor()
            If Page.IsPostBack Then Exit Sub

            hdVendorID.Value = "" : hdVendor.Value = ""

            strQry = "SELECT DISTINCT SRH.VendorID, ISNULL(ash.DisplayName,'') As Vendor " & _
                " FROM SampleRqstHdr SRH  " & _
                " INNER JOIN AssoHeader ash on ash.pRowID = SRH.VendorID " & _
                " WHERE SRH.pRowID in ('" & Replace(strIDs, "|", "','") & "') "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset Is Nothing OrElse Dataset.Tables(0).Rows.Count < 1 Then Exit Sub

            If Dataset.Tables(0).Rows.Count > 1 Then
                hdVendor.Value = Format(Dataset.Tables(0).Rows.Count, "##,##0") & " Vendors"
            Else
                hdVendorID.Value = Dataset.Tables(0).Rows(0).Item("VendorID")
                hdVendor.Value = Dataset.Tables(0).Rows(0).Item("Vendor")
            End If
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim intLoop As Integer
            Dim strStatus, arrID() As String
            Dim IsGenerateTnA As Boolean = False

            ' -- Initialize Variables -----------------------------------------------
            strStatus = Format(Val(hdStatus.Value), "00")
            If blnGeneratePOTnA Then
                If iDataType > 0 Then
                    IsGenerateTnA = Val(strStatus) = 0
                Else : IsGenerateTnA = Val(strStatus) = 20 OrElse Val(strStatus) = IIf(IsPOApprovalEnabled, 70, 0)
                End If
            End If
            ' -----------------------------------------------------------------------

            ' -- Check If MR is Selected --------------------------------------------
            If Trim(strIDs) = "" Then Exit Sub
            If cboMRTeam.Items.Count < 1 Or cboTeam.Items.Count < 1 Then Exit Sub
            If Trim(cboMRTeam.SelectedValue) = "" Or Trim(cboTeam.SelectedValue) = "" Then Exit Sub
            ' -----------------------------------------------------------------------

            ' -- Build Query --------------------------------------------------------
            strQry = " MRTeam = '" & Trim(cboMRTeam.SelectedValue) & "', TeamID = '" & Trim(cboTeam.SelectedValue) & "', "
            If blnShowCompany And iDataType < 1 And cboCompany.Items.Count > 0 Then
                If Trim(cboCompany.SelectedValue) <> "" Then strQry &= " CompanyID = '" & Trim(cboCompany.SelectedValue) & "', "
            End If
            If cboQR.Items.Count > 0 Then If Trim(cboQR.SelectedValue) <> "" Then strQry &= " QRID = '" & Trim(cboQR.SelectedValue) & "', "
            If cboLR.Items.Count > 0 Then If Trim(cboLR.SelectedValue) <> "" Then strQry &= " LRID = '" & Trim(cboLR.SelectedValue) & "', "
            If cboQPA.Items.Count > 0 Then If Trim(cboQPA.SelectedValue) <> "" Then strQry &= " QPAID = '" & Trim(cboQPA.SelectedValue) & "', "
            If cboMSD.Items.Count > 0 AndAlso iDataType < 1 Then If Trim(cboMSD.SelectedValue) <> "" Then strQry &= " MSDID = '" & Trim(cboMSD.SelectedValue) & "', "
            If cboTest.Items.Count > 0 AndAlso iDataType < 1 Then If Trim(cboTest.SelectedValue) <> "" Then strQry &= " TestTeamID = '" & Trim(cboTest.SelectedValue) & "', "
            If cboPOLevel.Items.Count > 1 AndAlso iDataType < 1 Then If Trim(cboPOLevel.SelectedValue) <> "" Then strQry &= " POLevelID = '" & Trim(cboPOLevel.SelectedValue) & "', "

            If blnEditVendor AndAlso Trim(hdVendorID.Value) <> "" Then
                strQry &= "VendorID1 = (CASE WHEN VendorID <> '" & Trim(hdVendorID.Value) & "' AND ISNULL(VendorID1,'') = '' THEN VendorID ELSE VendorID1 END ), "
                strQry &= "VendorID = (CASE WHEN VendorID <> '" & Trim(hdVendorID.Value) & "' Then '" & Trim(hdVendorID.Value) & "' Else VendorID END ), "
            End If

            strQry = " UPDATE " & IIf(iDataType > 0, "SampleRqstHdr", "POHdr") & " " _
                & " SET Status = '" & strStatus & "', " & strQry & " " _
                & "    recUser='" & CommonFxn.User.ID & "', recDt = getdate() " _
                & " WHERE pRowID in ('" & Replace(strIDs, "|", "','") & "') "
            ' -----------------------------------------------------------------------

            ' -- Execute Query ------------------------------------------------------
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg(CommonFxn.ErrObj.ErrorMessage)
                Exit Sub
            End If
            ' -----------------------------------------------------------------------

            ' -- Update Production Route --------------------------------------------
            If Not UpdateProductionRoute() Then
                ErrorCode2Msg(CommonFxn.ErrObj.ErrorMessage)
                Exit Sub
            End If
            ' -----------------------------------------------------------------------

            ' -- Generate TnA -------------------------------------------------------
            If IsGenerateTnA Then
                ' Generate TnA
                arrID = strIDs.Split("|")
                For intLoop = 0 To arrID.Length - 1
                    If Trim(arrID(intLoop)) <> "" Then
                        If (iDataType > 0) Then
                            POFxn.GenerateSampleTnA(Trim(arrID(intLoop)), Nothing, Nothing, False)
                        Else : POFxn.GeneratePOTnA(Trim(arrID(intLoop)))
                        End If
                    End If
                Next
            End If
            ' -----------------------------------------------------------------------

            ' -- Post Updation ------------------------------------------------------
            sbAddScript &= " WinReturn(); " & vbNewLine
            'sbAddScript &= " window.returnValue = 'reload'; " & vbNewLine
            'sbAddScript &= " window.close(); " & vbNewLine
            ' -----------------------------------------------------------------------

        End Sub
        Private Function UpdateProductionRoute() As Boolean
            If cboProductionRoute.Items.Count < 1 Then Return True
            If Trim(cboProductionRoute.SelectedValue) = "" Then Return True

            If iDataType > 0 Then
                strQry = " UPDATE ItemMst SET STTnAID = '" & Trim(cboProductionRoute.SelectedValue) & "' " & _
                    " FROM ItemMst itm  " & _
                    " INNER JOIN SampleRqstHdr sr On sr.ItemID = itm.pRowID  " & _
                    " INNER JOIN AssoHeader cust on cust.pRowID = sr.CustomerID  " & _
                    " WHERE sr.pRowID in ('" & Replace(strIDs, "|", "','") & "') " & _
                    "       AND ISNULL(itm.STTnAID,'') = '' AND ISNULL(cust.SRWorkFlowID,'') <> '" & Trim(cboProductionRoute.SelectedValue) & "' "
            Else
                strQry = " UPDATE ItemMst SET TnAID = '" & Trim(cboProductionRoute.SelectedValue) & "' " & _
                    " FROM ItemMst itm  " & _
                    " INNER JOIN POItemDtl POItemDtl On POItemDtl.ItemID = itm.pRowID  " & _
                    " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    " INNER JOIN AssoHeader cust on cust.pRowID = POHdr.CustomerID  " & _
                    " WHERE POHdr.pRowID in ('" & Replace(strIDs, "|", "','") & "') " & _
                    "       AND ISNULL(itm.TnAID,'') = '' AND ISNULL(cust.WorkFlowID,'') <> '" & Trim(cboProductionRoute.SelectedValue) & "' "
            End If
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = IIf(Trim(str0ErrCode) = "", False, True)
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client-side Scripting "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")

            sbScript.Append(" <script language='javascript' type='text/javascript' src='../../ajax/common.ashx'></script>")
            sbScript.Append(" <script language='javascript' type='text/javascript' src='../../ajax/BuyerEaseBH.EDIXAllocationHelp,BuyerEaseBH.ashx'></script>")
            '-----------------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            '---------------------Call Form-----------------------------------------------
            sbScript.Append("function CallForms(sFormID,sParam) {" & vbNewLine)
            sbScript.Append("   switch (sFormID) {" & vbNewLine)
            sbScript.Append("       case 'TEAMNAV': " & vbNewLine)
            sbScript.Append("           window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/Team/TeamNav.aspx?OptionId=301081000&TeamType='+sParam+'&pRowID=&Mode=1&Param=','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       case 'COM': " & vbNewLine)
            sbScript.Append("           window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/AssociateMaster/AssoRight.aspx?GenTypeID=90&OptionID=301087000&AssociateTypeID=&AssoType=&AssoID=&Mode=1&Param=1|','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       case 'ASSONAV': " & vbNewLine)
            sbScript.Append("           window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/AssociateMaster/AssoRight.aspx?GenTypeID=10&OptionID=301052000&AssociateTypeID='+sParam+'&AssoType='+sParam+'&AssoID=&Mode=1&Param=1|','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       case 'TNA': " & vbNewLine)
            sbScript.Append("           window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Tna/TnaNav.aspx?OptionID=301064000&ActivityCalendarType=" & IIf(iDataType < 1, 0, 10) & "&intmode=2','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("   } // Switch" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            '-----------------------------------------------------------------------------

            '-- Open Help-----------------------------------------------------------------
            sbScript.Append(" function OpenHelp(jHelpID, TxtText, txtID, jParam)" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            sbScript.Append("   var jSearchOn = '' ;" & vbNewLine)
            sbScript.Append("   if (jParam != null) { jSearchOn = " & Chr(34) & "Tna.ActivityCalendarType='" & Chr(34) & "+ jParam +" & Chr(34) & "' " & Chr(34) & "; }" & vbNewLine)
            sbScript.Append("   window.open('../helps/HelpForm.aspx?HelpNo=' + jHelpID + '&IdField='+txtID+'&TextField='+TxtText+'&TextAlso=T&SearchOn='+jSearchOn+'','_blank','toolbars=no, scrollbars, status=no, width=450, height=360');" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '-----------------------------------------------------------------------------

            '-- Page Submit --------------------------------------------------------------
            sbScript.Append(" function CallSubmit() {" & vbNewLine)
            sbScript.Append("   return true; " & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '-----------------------------------------------------------------------------

            '---------------------Page Exit-----------------------------------------------
            sbScript.Append(" function Home(){ parent.location='" & CommonFxn.GMainPage & "' ; }" & vbNewLine)
            '-----------------------------------------------------------------------------

            '---------------------Page Load-----------------------------------------------
            sbScript.Append(" function pLoad(){ " & vbNewLine)
            sbScript.Append("   InitJS('EDIXAllocationHelp', EDIXAllocationHelp, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '-----------------------------------------------------------------------------

            ' ---- Validate and Return ---------------------------------
            sbScript.Append("function WinReturn() {" & vbNewLine)
            If Trim(sC1Win) <> "" Then
                If Trim(sPostActionButton) <> "" Then sbScript.Append(" SetParentWindowAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            Else
                If Trim(sPostActionButton) <> "" Then sbScript.Append("SetParentAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            End If
            sbScript.Append("  jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
            If (Not String.IsNullOrEmpty(sbAddScript)) Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSAddScript" & Convert.ToString(Me.ClientID), "<script type='text/javascript' language='javascript'>" & sbAddScript & "</script>", False)
            End If
        End Sub
#End Region
    End Class
End Namespace
