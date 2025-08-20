Imports C1.Web.UI.Controls.C1Menu
Imports System.Data.OleDb
Imports System.Collections.Generic

Namespace BuyerEaseBH

    Partial Class DebitNoteEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public PDFFxn As PDFReportFunction
        Public dtHdr, dtInvDtl As DataTable
        Public DataSet As DataSet
        Public Ndr As DataRow
        Public blntempUploded As Boolean = False
        Public blnisProcessUploded As Boolean = False
        'Public dtHdr, dtItemDtl, dtPack, dtSize, dtFormType, dtTax, dtFormConfig, dtCommitNow, dt_TaxCalculation, dt_PORefNo As DataTable
        Public dtItemDtl, dtPack, dtSize, dtFormType, dtTax, dtFormConfig, dtCommitNow, dt_TaxCalculation, dt_PORefNo, dt_BusinessPercentage As DataTable
        Public intExShowNoShow As BuyerEaseBH.FrontCommon.FormContentShow
        Public strOptionID, strAssoType, strAssoID, strCurrConValue, strpRowID, strRemoveStatus, strCompanyID, strDNNoCaption, strProfileFileExtn, strProfileFileType, _
            strLogFileName, strHdrFileLogID, strMasterBLList, strAssoList, strContainerList, strFactoryID As String
        Public strParamString, strQry, strAuditLog, strSearchPageForString, strVPOTypeID As String
        Public intDtFormat, intMode, intCloseMe, intPageSize, intSelectedPage, intTotalPages, IsTabView As Integer
        Public dblTotalCommission, dblTotalComputed As Double
        Public strTaxesCalculation As String = "DEBITNOTEENTRY"
        Public TaxStatus As Boolean = False
        Public ContainerList As New SortedList
        Public AssoList As New SortedList
        Public blnRefresh, blnShowClaim, IsPOApprovalEnabled, blnExcelUploadEnable, blnSoneModification, blnDueDateMandatory, blnCommissionSetting, blnPenaltyApplicable, blnShowBusinessCompletionPercentage, blnRefreshMe As Boolean

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(DebitNoteEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '------------------------------------------------------------------

            strOptionID = Trim(Request("OptionID"))
            strAssoType = Trim(Request("AssoType"))
            strAssoID = Trim(Request("AssoID"))
            strpRowID = Trim(Request("pRowID"))
            strCompanyID = Trim(Request("CompanyID"))
            strMasterBLList = Trim(Request("hdMasterBL_List"))
            strFactoryID = Trim(Request("cboFactoryName"))
            strContainerList = ""
            strAssoList = ""

            Dim strVal() As String
            strVal = Trim(Request("HelpValue")).Split("|")
            If (strVal.Length > 2) Then
                strAssoType = Trim(strVal(0))
                strAssoID = Trim(strVal(1))
                strCompanyID = Trim(strVal(2))
            End If

            If Trim(Request("hdHdrRowID")) <> "" Then strpRowID = Trim(Request("hdHdrRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intPageSize = Val(CommonFxn.User.UserPreferences.Item("PageSize301043"))
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            strDNNoCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~81~81"))
            blnShowClaim = Val(CommonFxn.GetValidationValue(51)) > 0
            blnSoneModification = Val(CommonFxn.GetValidationValue(24)) > 0  'Added By Vinay Rai To Display Design Charge Field 
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
            TaxStatus = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
            blnDueDateMandatory = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~83~10")) > 0
            blnCommissionSetting = CommonFxn.GetValidationValue(108) > 0
            ' ----- Work on Paging ---------------------------------------------
            strSearchPageForString = Trim(Request("hdSearchPageForString"))

            intSelectedPage = Val(Request("hdSelectedPage"))
            If Page.IsPostBack Then
                intPageSize = Val(Request("hdPageSize"))
                If intPageSize < 1 Then intPageSize = 50
                If Val(CommonFxn.User.UserPreferences.Item("PageSize301043")) <> intPageSize Then
                    FrontObject.SetCollection(CommonFxn.User.UserPreferences, intPageSize, "PageSize301043")
                    CommonFxn.ExecuteQuery("Update UserMaster set PageSize301043 = " & intPageSize & " Where pUserID = '" & CommonFxn.User.ID & "' ")
                End If
            End If
            ' ------------------------------------------------------------------

            If Not Page.Request.Params("__EVENTTARGET") Is Nothing AndAlso Page.Request.Params("__EVENTTARGET").ToString() <> "" Then
                If Page.FindControl(Page.Request.Params("__EVENTTARGET")).ID = "cboMasterBL" Then
                    cboContainer.SelectedValue = "0"
                End If
                'cboAssoName.SelectedValue = "0"
            End If

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            btnSubmit.Attributes.Add("onclick", "return callSubmit(true)")
            btnSubmitPaging.Attributes.Add("onclick", "return callSubmit(false)")
            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the " & strDNNoCaption & "?');")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the " & strDNNoCaption & "?');")
            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CANCEL the " & strDNNoCaption & "?');")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the " & strDNNoCaption & "?');")
            btnBreak.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to Generate Multiple " & strDNNoCaption & " From this " & strDNNoCaption & "?');")
            btnRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to REWORK the " & strDNNoCaption & "?');")

            Me.Title = strDNNoCaption

            ErrorCode2Msg("")
        End Sub
#Region " Display Taxes Calculation "
        Protected Sub DisplayHTMLTaxesCal(ByVal sSectionName As String)
            Dim intShowNoShow As FrontCommon.FormContentShow
            intShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)
            'Response.Write("<table name='VPODebitNoteCalculation_TBL' id='VPODebitNoteCalculation_TBL' " _
            '    & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
            '    & " cellspacing='0' cellpadding='0' width='60%' border='0' align='Center'>")
            '' -- Item Header --------------------------------------
            'Response.Write("<tr class='silver' height='22'>")

            'Response.Write("<td colspan='2' class='BorderLeftSilver BorderTopSilver'>")
            'Response.Write("&nbsp;<img style='cursor: pointer' " & _
            ' " onclick='ShowTree(" & Chr(34) & "VPODebitNoteCalculation" & Chr(34) & ", true)' " & _
            ' " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            '         & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
            ' " name='exImgVPODebitNoteCalculation' id='exImgVPODebitNoteCalculation' />")
            'Response.Write("&nbsp;<a id='aVPODebitNoteCalculation' name='aVPODebitNoteCalculation' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPODebitNoteCalculation" & Chr(34) & ", true)'>")
            'Response.Write("Debit Note Calculation</a>")
            'Response.Write("</td>")

            'Response.Write("<td " _
            '                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
            '                & " colspan='3' align='right' class='BorderTopSilver'>&nbsp;")

            'Response.Write("</td>")



            'Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            'Response.Write("</td>")

            'Response.Write("</tr>")

            'Response.Write("<tr id='exVPODebitNoteCalculation' name='exVPODebitNoteCalculation' " _
            '               & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            'Response.Write("<td colspan='6' width='100%' valign='top' class='BorderBottomSilver BorderRightSilver' >")
            If TaxStatus = True Then
                Response.Write("<table width='100%' border='0' cellspacing='0' cellpadding='0'><tr><td width='100%' align='center' valign='top'>")

                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='1'>")

                Response.Write("<tr height='22' class='silver'>")

                Response.Write("<td colspan='3' valign='top' width='78.5%'>")
                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                 " onclick='ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' " & _
                 " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                         & "/sysImages/" & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                 " name='exImg" & sSectionName & "' id='exImg" & sSectionName & "' />")



                Response.Write("&nbsp;<a id='txtCal' name='txtCal' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' style='Font-Weight:" & IIf(intShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";'>")
                Response.Write("Taxes Calculation</a>")
                Response.Write("</td>")



                'Response.Write("<td id='ex" & sSectionName & "' name='ex" & sSectionName & "' " _
                '                & " style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                '                & " colspan='2' align='right' class=''>&nbsp;")

                'Response.Write("</td>")

                Response.Write("<td align='right' valign='top'>")

                Response.Write("<input type='hidden' name='hdID_" & sSectionName & "' id='hdID_" & sSectionName & "' />")
                Response.Write("<input type='hidden' name='hdTxt_" & sSectionName & "' id='hdTxt_" & sSectionName & "' />")
                Response.Write("<input type='hidden' name='hdSave_" & sSectionName & "' id='hdSave_" & sSectionName & "' />")
                Response.Write("<input type='hidden' name='hdSave_" & strTaxesCalculation & "' id='hdSave_" & strTaxesCalculation & "'/>")

                Response.Write("<input type='button' name='btnSelected_" & sSectionName & "' id='btnSelected_" & sSectionName & "' " _
                                  & " onclick='Section_HelpSelected(" & Chr(34) & sSectionName & Chr(34) & ")' style='width:0px;height:0px;visibility:hidden;' />")

                Response.Write("<img title='Add New' style='cursor: pointer' onclick='javascript:jsOpenHelp(" & Chr(34) & "1022" & Chr(34) & "," & Chr(34) & "hdTxt_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "hdID_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "btnSelected_" & sSectionName & "" & Chr(34) & ")' " _
                       & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                       & " alt='Select Taxes Type' name='imgHelp' />&nbsp;")


                Response.Write("<img title='Configuration' style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & "115" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                    & " alt='Configure Taxes' name='imgHelp' />")
                Response.Write("  <a href='#Top' class='AncHomePage XXSmall'>Top</a>")
                Response.Write("</tr>")



                Response.Write("<tr id='ex" + sSectionName + "' name='ex" + sSectionName + "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")

                Response.Write("<td nowrap colspan = '6' align='left' valign='top'>")

                Response.Write("<table id='TBL_" + sSectionName + "' name='TBL_" + sSectionName + "' cellspacing='0' cellpadding='1' width='100%' border='0'></table> ")



                Response.Write("</td>")

                Response.Write("</tr>")
                Response.Write("</table>")
                ' Response.Write("<br>")

                Response.Write("</td></tr></table>")


                Response.Write("</td>")

                Response.Write("</tr>")
            End If
            Response.Write("<tr id='exVPODebitNoteCalculation' name='exVPODebitNoteCalculation' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")
            Response.Write("<td colspan='6' width='100%' class='BorderLeftSilver BorderRightSilver yellow Bold'>")
            Response.Write("</td></tr></table>")
            ' Response.Write("<table width='100%'><tr><td>")

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='1'><tr height='22px'>")
            Response.Write("<td class='InputNoBorder questext2 yellow Bold'  width='30%'>")
            'TotalValue = IIf(strVPOTypeID = "31", CalculateTotalAmount(), 0)
            Response.Write("&nbsp;Total Amount:<input id='txtTotalCost' name='txtTotalCost' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            Response.Write("<td class='InputNoBorder questext2 yellow Bold'  width='40%'>")
            If TaxStatus Then
                Response.Write("&nbsp;Total Tax:<input id='txtVPOTotalTax' name='txtVPOTotalTax' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            End If
            Response.Write("</td>")


            Response.Write("<td class='InputNoBorder questext2 yellow Bold'  width='30%'>")
            Response.Write("&nbsp;Net Amount:<input id='txtValueTotalAmount' name='txtValueTotalAmount' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            Response.Write("</tr></table>")

            Response.Write("</td>")

            Response.Write("</tr>")
            'Response.Write("<tr >")
            'Response.Write("<td colspan='6' width='100%' class='BorderTopSilver'>")
            'Response.Write("</td></tr>")

            Response.Write("</table>")
            Response.Write("<br><br>")
        End Sub
#End Region
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("DEBITNOTEENTRY")
            BuildDocMenu()
            BuildClientSideScript()
        End Sub
        Protected Function BuildClientSideScript_TaxCalcultion() As String
            Dim i As Integer
            Dim strSomeScript, sPaymentModeArray, sPaymentModeValidation As String

            strSomeScript = "" : sPaymentModeValidation = "" : sPaymentModeArray = ""

            ' --- Put Data --------------------------------------------------------------------------------- 

            strSomeScript = "SetVPOCalculationVar('" & strVPOTypeID & "','" & strTaxesCalculation & "','" & sPaymentModeArray & "','" & sPaymentModeValidation & "');" & vbNewLine

            If IsNothing(dt_TaxCalculation) Then Return ""
            If dt_TaxCalculation.Rows.Count > 0 Then
                For i = 0 To dt_TaxCalculation.Rows.Count - 1
                    strSomeScript &= "Section_Add('" & strTaxesCalculation & "',5,1,0, " _
               & " " & Math.Max(Val(dt_TaxCalculation.Rows(i).Item("recEnable")), Val(dt_TaxCalculation.Rows(i).Item("Select"))) & ", " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("Row_ID")) & "', " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadID")) & "', " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadName")) & "', " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaType")) & ", " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaValue")) & ", " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxCalculateValue")) & ", " _
               & " " & Val(dtHdr.Rows(0).Item("Status").ToString()) & " " _
               & " );" & vbNewLine
                Next
            End If
            'For Grand Total

            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            'strSomeScript &= "Material_01_SetIndex(Material_01_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function


        Private Sub BuildDocMenu()
            Dim c1MenuItem As New C1MenuItem

            C1MenuDocPrint.Items.Clear()


            ' --- Save ---------------------------------------
            If btnSubmit.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")", "..\sysImages\icon_Save.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Rework PO -----------------------------------
            If btnRework.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", "..\sysImages\undo.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Hold ---------------------------------------
            If btnHold.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Hold", "javascript:ClickServerSizeButton(" & Chr(34) & btnHold.ClientID & Chr(34) & ")", "..\sysImages\flag_red.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Cancel --------------------------------------
            If btnCancel.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Cancel", "javascript:ClickServerSizeButton(" & Chr(34) & btnCancel.ClientID & Chr(34) & ")", "..\sysImages\BookClosr.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Close --------------------------------------
            If btnClose.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")", "..\sysImages\icon_book.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Delete PO -----------------------------------
            If btnDelete.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", "..\sysImages\cross.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' === Print Sub Menu ================================================================
            If Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Print", "", "..\sysImages\Print.jpg")
                C1MenuDocPrint.Items.Add(c1MenuItem)

                ' --- Build Menu ---------------------------------
                'If CommonFxn.GetOption("301043032") Then
                If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "032") Then
                    FrontObject.CreateChildC1MenuItem(c1MenuItem, 101, "Commission Note", "javascript:OpenDebitNoteReport('DNSHEET_BASIC_DIVINE','" & strpRowID & "',0)")
                    '---------------------Commission note for Apparel Sourcing ------------------------------------------------------------------
                ElseIf CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "034") Then
                    ' FrontObject.CreateChildC1MenuItem(c1MenuItem, 101, "Commission Note", "javascript:OpenDebitNoteReport('APPAREL','" & strpRowID & "',0)")
                    FrontObject.CreateChildC1MenuItem(c1MenuItem, 101, "Commission Note", "javascript:OpenDebitNoteReport('DNSHEET_BASIC','" & strpRowID & "',0)")
                ElseIf CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "040") Then
                    FrontObject.CreateChildC1MenuItem(c1MenuItem, 102, "Commission Note", "javascript:OpenDebitNoteReport('DNSHEET_EASTEND','" & strpRowID & "',0)")
                Else
                    FrontObject.CreateChildC1MenuItem(c1MenuItem, 101, "Commission Note", "javascript:OpenDebitNoteReport('DNSHEET_BASIC','" & strpRowID & "',0)")
                End If
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 103, "Container wise", "javascript:OpenDebitNoteReport('DNSHEET_CONTAINERWISE','" & strpRowID & "',0)")
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 105, "Port wise", "javascript:OpenDebitNoteReport('DNSHEET_PORTWISE','" & strpRowID & "',3)")
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 104, "PO Wise", "javascript:OpenDebitNoteReport('DNSHEETPoWise','" & strpRowID & "',0)")
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 107, "Customizable", "javascript:OpenDebitNoteReport('DNSHEET_XL','" & strpRowID & "',2)")
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 108, "Commission Note (Buyer Copy)", "javascript:OpenDebitNoteReport('DNSHEET_BASIC_BUYERCOPY','" & strpRowID & "',4)")
                If blnSoneModification Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 108, "Design Charge", "javascript:OpenDebitNoteReport('DC_BASIC','" & strpRowID & "',0)")
                '------------------------------------ Commission Note for Apparel Sourcing by Anoop Rai --------------------------------------------------
                'If CommonFxn.GetOption("301043034") Then
                '    FrontObject.CreateChildC1MenuItem(c1MenuItem, 101, "Commission Note", "javascript:OpenDebitNoteReport('APPAREL','" & strpRowID & "',0)")
                'End If
                ' -----------------------------------------------
                '------------------------------------ Commission Note In Excel for Divine Sourcing by Anoop Rai --------------------------------------------------
                If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "036") Then
                    FrontObject.CreateChildC1MenuItem(c1MenuItem, 109, "Commission Note in Excel", "javascript:jsOpenExcelReport('DNSHEEDIVINE_XL','" & strpRowID & "',2)")
                End If
            End If

            ' --- Break Commissin Note MasterBL Wise -----------------------------------
            If btnBreak.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Split", "javascript:ClickServerSizeButton(" & Chr(34) & btnBreak.ClientID & Chr(34) & ")", "..\sysImages\icon_Save.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' ===================================================================================
            C1MenuDocPrint.Visible = C1MenuDocPrint.Items.Count > 0
            C1MenuDocPrint.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strView As String
            Dim blnDelete, blnApprove, blnBreak As Boolean

            If CommonFxn.User.ContactType > 0 Then Return False
            '======== Load Query ==========================================================================
            '-------- Load Header ---------------------------------------------
            strQry = "Select DNHdr.pRowID, DNHdr.DNNo, ISNULL(DNHdr.DNRefNo,'') as DNRefNo, DNHdr.DNDt, DNHdr.DNDueDt, DNHdr.DNAmount, DNHdr.DNRemarks, DNHdr.AutoCompute, " & _
                " DNHdr.AssociateTypeID, sys.SubDescr As AssociateTypeName, " & _
                " DNHdr.AssoID, ISNULL(Asso.DisplayName,'') as AssoName, " & _
                " DNHdr.CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(DNHdr.FinYearID,'') As FinYearID, " & _
                " ISNULL(DnHdr.BankID,'') As BankID," & _
                " ISNULL(DNHdr.DepartmentID,'') as DepartmentID, ISNULL(DNHdr.AssoContactID,'') As AssoContactID,ISNULL(DNHdr.AssoFinanceID,'') As AssoFinanceID, ISNULL(DNHdr.AssoAddressID,'') As AssoAddressID,ISNULL(DNHdr.AssoShipToID,'') As AssoShipToID, " & _
                " ISNULL(DNHdr.CurrencyID,'') as CurrencyID, " & _
                " " & _
                " ReceivedTD = ISNULL((Select SUM( (DNRcptDtl.RcptAmount+DNRcptDtl.WaivedAmount) / (Case When DNRcptDtl.CurrConv > 0 Then DNRcptDtl.CurrConv Else 1 End) ) " & _
                "           From DNRcptDtl " & _
                "           Inner Join DNDtl on DNRcptDtl.DNDtlID=DNDtl.pRowID " & _
                "           Where DNDtl.DNHdrID = DNHdr.pRowID),0), " & _
                " ClaimSettled = ISNULL((Select Sum(cDtl.AdjustNow) From DNDtl " & _
                "       Inner Join ClaimBHAdjustDtl cDtl on cDtl.DNDtlID = DNDtl.pRowID " & _
                "       Where DNDtl.DNHdrID = DNHdr.pRowID), 0), " & _
                " ClaimPending2Settled = (Case When Convert(int,DNHdr.AssociateTypeID) = 1 Then dbo.GetClaimPending2Settled(DNHdr.AssoID,1) Else Convert(money,0) End), " & _
                " " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", DNHdr.recAddDt) As recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", DNHdr.recDt) As recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, DNHdr.Status,Isnull(DNHdr.LogFileName,'') LogFileName,Isnull(DNHdr.TaxAmount,'0') TaxAmount, " & _
                " ISNULL(DNHdr.CommissionSettingPenaltyPage,0) As Penalty, " & _
                " CalcDNAmount = ISNULL((Select Sum(CalcDNAmount) From DNDtl Where DNHDrID = '" & Trim(strpRowID) & "'),0)," & _
                " ISNULL(DNHdr.DivisionCode,'') As DivisionCode " & _
                " From DNHdr " & _
                " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = DNHdr.AssociateTypeID " & _
                " Inner Join AssoHeader Asso On Asso.pRowID = DNHdr.AssoID  " & _
                " Left Join AssoHeader Co On Co.pRowID = DNHdr.CompanyID " & _
                " Left Join UserMaster um On um.pUserID = DNHdr.recUser " & _
                " Where DNHdr.pRowID = '" & Trim(strpRowID) & "' "
            '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            '==============================================================================================

            '======== Set Add Mode ========================================================================
            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                Ndr = dtHdr.NewRow()
                Ndr.Item("pRowID") = ""
                Ndr.Item("DNNo") = ""
                Ndr.Item("DNRefNo") = ""
                Ndr.Item("DNDt") = System.DateTime.Now
                Ndr.Item("DNDueDt") = DBNull.Value
                Ndr.Item("DNAmount") = 0
                Ndr.Item("CalcDNAmount") = 0
                Ndr.Item("ReceivedTD") = 0
                Ndr.Item("ClaimSettled") = 0
                Ndr.Item("Penalty") = 0
                If Val(strAssoType) = 1 Then
                    Ndr.Item("ClaimPending2Settled") = Val(FrontObject.RetrieveInfo("", "", " dbo.GetClaimPending2Settled('" & strAssoID & "',1)"))
                Else : Ndr.Item("ClaimPending2Settled") = 0
                End If

                Ndr.Item("DNRemarks") = ""
                Ndr.Item("AutoCompute") = 1

                Ndr.Item("AssociateTypeID") = strAssoType
                Ndr.Item("AssociateTypeName") = ""
                Ndr.Item("AssoID") = strAssoID
                Ndr.Item("AssoName") = ""
                Ndr.Item("CompanyID") = strCompanyID
                Ndr.Item("CompanyName") = ""
                Ndr.Item("BankID") = ""
                Ndr.Item("FinYearID") = ""
                Ndr.Item("DepartmentID") = ""
                Ndr.Item("AssoAddressID") = ""
                Ndr.Item("AssoShipToID") = ""
                Ndr.Item("AssoContactID") = ""
                Ndr.Item("AssoFinanceID") = ""
                Ndr.Item("CurrencyID") = ""
                Ndr.Item("recUserName") = ""
                Ndr.Item("Status") = 0
                Ndr.Item("LogFileName") = ""
                Ndr.Item("TaxAmount") = "0"
                Ndr.Item("DivisionCode") = ""
                '-------- Load Default Values -------------------------------------
                strQry = "Select sys.SubDescr As AssociateTypeName, ISNULL(Asso.DisplayName,'') As AssoName, " & _
                    " ISNULL(Asso.CurrencyID,'') As CurrencyID " & _
                    " From AssoHeader Asso " & _
                    " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = Asso.AssociateTypeID " & _
                    " Where Asso.AssociateTypeID = '" & strAssoType & "' And Asso.pRowID='" & strAssoID & "'"
                DataSet = CommonFxn.GetData(strQry)
                Ndr.Item("AssociateTypeName") = Trim(DataSet.Tables(0).Rows(0).Item("AssociateTypeName"))
                Ndr.Item("AssoName") = Trim(DataSet.Tables(0).Rows(0).Item("AssoName"))
                Ndr.Item("CurrencyID") = Trim(DataSet.Tables(0).Rows(0).Item("CurrencyID"))
                If Trim(strCompanyID) <> "" Then Ndr.Item("CompanyName") = FrontObject.RetrieveInfo("AssoHeader", "pRowID = '" & strCompanyID & "'", "DisplayName")
                '------------------------------------------------------------------
                dtHdr.Rows.Add(Ndr)
            Else
                intMode = 0
                strAssoType = Trim(dtHdr.Rows(0).Item("AssociateTypeID"))
                strAssoID = Trim(dtHdr.Rows(0).Item("AssoID"))
                strCompanyID = Trim(dtHdr.Rows(0).Item("CompanyID"))
                ' Audit Log
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            '==============================================================================================

            '======== Set Form Objects ====================================================================
            If Not IsPostBack Then
                FrontObject.FillGenDef(cboCurrency, "180", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End") ' , "", "[not selected]")
                FrontObject.FillAssociateContact(cboAssoContact, strAssoType, strAssoID, "[Not Selected]", dtHdr.Rows(0).Item("AssoContactID"))
                FrontObject.FillAssociateContact(cboFinanceOfficer, strAssoType, strAssoID, "[Not Selected]", dtHdr.Rows(0).Item("AssoFinanceID"), " ac.ContType='42'")
                FrontObject.FillAssociateAddress(cboAssoAddress, strAssoType, strAssoID, "AddrType < 30", "[Not Selected]")
                FrontObject.FillAssociateAddress(cboShipto, strAssoType, strAssoID, "AddrType < 30", "[Not Selected]")
                FrontObject.FillAssociateAddress(cboBank, "91", strCompanyID, "AddrType=35", "[Not Selected]")
                FrontObject.FindDropDown(cboAssoContact, Trim(dtHdr.Rows(0).Item("AssoContactID")))
                FrontObject.FindDropDown(cboFinanceOfficer, Trim(dtHdr.Rows(0).Item("AssoFinanceID")))
                FrontObject.FindDropDown(cboAssoAddress, Trim(dtHdr.Rows(0).Item("AssoAddressID")))
                FrontObject.FindDropDown(cboShipTo, Trim(dtHdr.Rows(0).Item("AssoShipToID")))
                FrontObject.FindDropDown(cboBank, Trim(dtHdr.Rows(0).Item("BankID")))
                FrontObject.FindDropDown(cboCurrency, Trim(dtHdr.Rows(0).Item("CurrencyID")))
                FrontObject.FillAssociateFactory(cboFactoryName, 2, strAssoID)

                If strAssoType = "01" Then
                    FrontObject.FillCustomerDepartment(cboDepartment, strAssoID, "[Not Selected]", "", False)
                    FrontObject.FindDropDown(cboDepartment, Trim(dtHdr.Rows(0).Item("DepartmentID")))
                End If
            End If
            '==============================================================================================

            '======== Check User Access Rights ============================================================
            If intMode = 1 Then     ' Add Mode
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            ElseIf Val(dtHdr.Rows(0).Item("Status")) < 20 Then
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
                If intMode = 0 Then If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") Then Return False
            End If
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnBreak = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "050")
            blnExcelUploadEnable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
            '==============================================================================================

            '======== Set Form Objects ====================================================================
            cboAssoContact.Visible = intMode > 0 And cboAssoContact.Items.Count > 1
            cboFinanceOfficer.Visible = intMode > 0 And cboFinanceOfficer.Items.Count > 1
            cboBank.Visible = intMode > 0 And cboBank.Items.Count > 1

            cboDepartment.Visible = intMode > 0 And cboDepartment.Items.Count > 1
            cboCurrency.Visible = intMode > 0 And cboCurrency.Items.Count > 1 ' And Val(dtHdr.Rows(0).Item("DNAmount")) = 0
            cboCurrency.Enabled = Val(dtHdr.Rows(0).Item("DNAmount")) = 0

            btnSubmit.Visible = intMode > 0
            btnDelete.Visible = blnDelete And Trim(strpRowID) <> "" And dtHdr.Rows(0).Item("ReceivedTD") <= 0 And dtHdr.Rows(0).Item("ClaimSettled") <= 0 And Val(dtHdr.Rows(0).Item("Status")) < 20
            btnBreak.Visible = blnBreak And Trim(strpRowID) <> "" And dtHdr.Rows(0).Item("ReceivedTD") <= 0 And dtHdr.Rows(0).Item("ClaimSettled") <= 0 And Val(dtHdr.Rows(0).Item("Status")) < 20
            btnCancel.Visible = blnApprove And Trim(strpRowID) <> "" And dtHdr.Rows(0).Item("ReceivedTD") <= 0 And dtHdr.Rows(0).Item("ClaimSettled") <= 0 And Val(dtHdr.Rows(0).Item("Status")) < 20
            btnClose.Visible = blnApprove And Trim(strpRowID) <> "" And dtHdr.Rows(0).Item("ReceivedTD") > 0 And dtHdr.Rows(0).Item("ClaimSettled") <= 0 And Val(dtHdr.Rows(0).Item("Status")) < 20
            btnHold.Visible = blnApprove And Trim(strpRowID) <> "" And Val(dtHdr.Rows(0).Item("Status")) < 20
            btnRework.Visible = blnApprove And Trim(strpRowID) <> "" And Val(dtHdr.Rows(0).Item("Status")) >= 20
            '==============================================================================================

            '======== Load Invoices =======================================================================
            '-------- View for Selected Invoices for the Debit Note -----------
            strView = " Select DNDtl.pRowID, DNDtl.CurrConv, DNDtl.CalcDNAmount, DNDtl.DNAmount, " & _
                " dn.InvHdrID, dn.AssoID2, dn.CurrencyID, dn.InvAmount, dn.CommissionAmount, " & _
                " " & _
                " RecdTD = ISNULL((Select SUM( (DNRcptDtl.RcptAmount+DNRcptDtl.WaivedAmount) / (Case When DNRcptDtl.CurrConv > 0 Then DNRcptDtl.CurrConv Else 1 End) ) " & _
                "            From DNRcptDtl " & _
                "            Inner Join DNRcptHdr on DNRcptHdr.pRowID = DNRcptDtl.RcptHdrID And DNRcptHdr.Status <> 50 " & _
                "            Where DNRcptDtl.DNDtlID = DNDtl.pRowID),0), " & _
                " ClaimSettled = ISNULL((Select Sum(cDtl.AdjustNow) From ClaimBHAdjustDtl cDtl Where cDtl.DNDtlID = DNDtl.pRowID), 0), " & _
                " " & _
                " 1 As IsSelected, 0 as recDirty, ISNULL(dn.DCPage,0) As DCPage, ISNULL(dn.PMPage,0) As PMPage " & _
                " From DNDtl " & _
                " Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
                " Inner Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
                "       And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID " & _
                " Where DNDtl.DNHdrID = '" & Trim(strpRowID) & "'"
            '------------------------------------------------------------------

            '-------- View for Invoices pending for Debit Note ----------------

            'Make the changes by NT for not showing the Invocie in Krimson case on 09-Jan-2012
            'If intMode > 0 Then
            '    strView &= "            UNION               " & _
            '        " Select Convert(char(10),'') As pRowID, Convert(money,0) As CurrConv, " & _
            '        " 0 As CalcDNAmount, 0 As DNAmount, " & _
            '        " dn.InvHdrID, dn.AssoID2, dn.CurrencyID, dn.InvAmount, dn.CommissionAmount, " & _
            '        " Convert(money,0) As RecdTD, 0 As IsSelected, 0 as recDirty " & _
            '        " From DNInvoiceDtl dn " & _
            '        " Where dn.AssociateTypeID = '" & Trim(strAssoType) & "' AND dn.AssoID = '" & Trim(strAssoID) & "' " & _
            '        "   And dn.CommissionDt is not null And Dn.CompanyID='" & Trim(strCompanyID) & "'" & _
            '        "   And dn.AssociateTypeID +'|'+ dn.AssoID +'|'+ dn.InvHdrID +'|'+ dn.CompanyID not in  " & _
            '        "          ( Select AnyDNH.AssociateTypeID +'|'+ AnyDNH.AssoID +'|'+ AnyDND.InvHdrID +'|'+ AnyDND.InvHdrID + '|'+AnyDNH.CompanyID " & _
            '        "              From DNDtl AnyDND " & _
            '        "              Inner Join DNHdr AnyDNH on AnyDNH.pRowID = AnyDND.DNHdrID And AnyDNH.Status <> 50 " & _
            '        "              Where AnyDNH.AssociateTypeID = dn.AssociateTypeID " & _
            '        "                  And AnyDNH.AssoID = dn.AssoID " & _
            '        "                  And AnyDND.InvHdrID = dn.InvHdrID " & _
            '        "          ) "
            'End If
            'after Changes Case

            'Befor Changes Case
            If intMode > 0 Then
                strView &= "            UNION               " & _
                    " Select Convert(char(10),'') As pRowID, dn.ConRateINR As CurrConv, " & _
                    " 0 As CalcDNAmount, 0 As DNAmount, " & _
                    " dn.InvHdrID, dn.AssoID2, dn.CurrencyID, dn.InvAmount, " & _
                    " CommissionAmount = Case When dn.IsOnVisit > 0 Then dn.CommissionAmountAmt Else dn.CommissionAmount End ,  " & _
                    " Convert(money,0) As RecdTD, Convert(money,0) As ClaimSettled, 0 As IsSelected, 0 as recDirty, " & _
                    " ISNULL(dn.DCPage,0) As DCPage, ISNULL(dn.PMPage,0) As PMPage " & _
                    " From DNInvoiceDtl dn " & _
                    " Where dn.AssociateTypeID = '" & Trim(strAssoType) & "' AND dn.AssoID = '" & Trim(strAssoID) & "' " & _
                    "" & IIf(strFactoryID <> "", " And Exists (Select * From POHdr Inner Join POItemHdr POIH On POIH.POID = POHdr.pRowID Inner Join InvoicePoDtl iDtl On iDtl.POItemHDrID = POIH.pRowID Where iDtl.InvHdrID = dn.InvHdrID And POHdr.VendorID2= '" & strFactoryID & "')", "") & _
                    "   AND dn.ExcludeFromDebitNote < 1 /* AND And dn.CommissionDt is null */ " & _
                    "   And Dn.CompanyID='" & Trim(strCompanyID) & "'" & _
                    "   And dn.AssociateTypeID +'|'+ dn.AssoID +'|'+ dn.InvHdrID +'|'+ dn.CompanyID not in  " & _
                    "          ( Select AnyDNH.AssociateTypeID +'|'+ AnyDNH.AssoID +'|'+ AnyDND.InvHdrID + '|'+AnyDNH.CompanyID " & _
                    "              From DNDtl AnyDND " & _
                    "              Inner Join DNHdr AnyDNH on AnyDNH.pRowID = AnyDND.DNHdrID And AnyDNH.Status <> 50 " & _
                    "              Where AnyDNH.AssociateTypeID = dn.AssociateTypeID " & _
                    "                  And AnyDNH.AssoID = dn.AssoID " & _
                    "                  And AnyDND.InvHdrID = dn.InvHdrID " & _
                    "          ) "

            End If
            'End Befor Changes Cose
            '------------------------------------------------------------------

            '-------- Load Invoice Details ------------------------------------
            If intMode > 1 Then
                strQry = " Select Convert(int,0) as SrNo, tbl.pRowID, ISNULL(tbl.IsSelected,0) As IsSelected, "
            Else
                If blnisProcessUploded Then
                    strQry = " Select Convert(int,0) as SrNo, tbl.pRowID,  IsSelected=case when (Select count(dtl.pRowId) from  DebitNoteFileLogDtl dtl Inner Join DebitNoteFileLog log on log.pRowID=dtl.LogHdrID" & _
               " where Replace(ltrim(rtrim(dtl.InvoiceNo)),' ','')=Replace(ltrim(rtrim(iHdr.InvNo)),' ','') and Round(CONVERT(money, dtl.Amount),2) = Round(CONVERT(money, tbl.CommissionAmount),2) and Ltrim(rtrim(dtl.FileName))='" & Trim(hdnlogFile.Value) & "' )>0 Then 1 else ISNULL(tbl.IsSelected,0) end , "
                Else
                    strQry = " Select Convert(int,0) as SrNo, tbl.pRowID, ISNULL(tbl.IsSelected,0) As IsSelected, "
                End If
            End If
            strQry &= "  tbl.recDirty, tbl.AssoID2, a.DisplayName As PartyName, " & _
                 " tbl.CurrConv, tbl.InvAmount, Round(CONVERT(money, tbl.CommissionAmount),2) CommissionAmount, tbl.RecdTD, tbl.ClaimSettled, tbl.CalcDNAmount, ISNULL(tbl.DNAmount ,0.00) As DNAmount, " & _
                 " " & _
                 " tbl.InvHdrID,Replace(ltrim(rtrim(iHdr.InvNo)),' ','') InvNo, iHdr.InvDt, ISNULL(umLR.UserName,'') As LR, isnull(iHdr.FCRNo,'')FCRNo, iHdr.FCRDate , " & _
                 " ISNULL(vAWB.pRowID,'') As AWBID, ISNULL(vAWB.AWBNo,'') As AWBNo, vAWB.AwbDate, ISNULL(vAWB.HAWBNo,'') As HAWBNo, " & _
                 " ISNULL(VH.pRowID,'') as VesselID, ISNULL(VH.VesselDescr,'') As VesselDescr, VH.ETD, VH.ActETD, " & _
                 " dbo.GetContainerStringFromInvoice(tbl.InvHdrID) As ContainerNo, " & _
                 " ISNULL(iHdr.CurrencyID,'') As CurrencyID, " & _
                 " CurrencyDescr = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
                 " tbl.DCPage, tbl.PMPage " & _
                 " " & _
                 " From (" & strView & ") tbl " & _
                 " Inner Join InvoiceHdr iHdr on iHdr.pRowID = tbl.InvHdrID " & _
                 " Inner Join AssoHeader a on a.pRowID = tbl.AssoID2 " & _
                 " Left Join SubTeamHeader umLR on umLR.pRowID=iHdr.LrID " & _
                 " Left Join GenMst gdCurr on gdCurr.pGenRowID = iHdr.CurrencyID " & _
                 " Left Join VesselAwbDtl vAWB on vAWB.pRowID = iHdr.AWBNo " & _
                 " Left Join VesselHeader VH on VH.pRowID = vAWB.VesselHdrID " & _
                 " Where Convert(int, iHdr.Status) = 20 "

            If Request("txtMasterBL") <> "" Then
                strQry &= " And ISNULL(vAWB.HAWBNo,'') = '" & Replace(Request("txtMasterBL"), "'", "''") & "'"
            End If

            If cboContainer.SelectedValue <> "0" Then
                strQry &= " And CharIndex('_" & cboContainer.SelectedItem.Text & "_'," & " '_' + dbo.GetContainerStringFromInvoice(tbl.InvHdrID) + '_') > 0 "
            End If
            If cboAssoName.SelectedValue <> "0" Then
                strQry &= " And a.DisplayName ='" & Trim(cboAssoName.SelectedItem.Text) & "'"
            End If

            If blnisProcessUploded Then
                strQry &= " " & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~83~01")) < 1, "And VH.ActETD is not null", "") & " " & _
               " Order by IsSelected Desc"
            Else
                strQry &= " " & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~83~01")) < 1, "And VH.ActETD is not null", "") & " " & _
               " Order by tbl.IsSelected Desc, iHdr.InvDt Asc, iHdr.InvNo "
            End If

            '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtInvDtl = DataSet.Tables(0)
            If blnisProcessUploded Then
                Dim viewSelect As DataView = New DataView(dtInvDtl)
                viewSelect.RowFilter = "IsSelected=1"
                If viewSelect.Count > 10 Then
                    intPageSize = viewSelect.Count
                End If
            End If
            '==============================================================================================

            If blnCommissionSetting Then
                ' Load data to show Business Completion % Department wise
                strQry = "Exec GetBusinessPercentage @DNHdrID = '" & Trim(strpRowID) & "'"
                DataSet = CommonFxn.GetData(strQry)
                dt_BusinessPercentage = DataSet.Tables(0)
                If Not IsNothing(dt_BusinessPercentage) Then
                    blnShowBusinessCompletionPercentage = dt_BusinessPercentage.Rows.Count > 0
                Else : blnShowBusinessCompletionPercentage = False
                End If
            End If

            ' == Put Row Sr No. =========================================================================================
            Dim intLoop As Integer
            For intLoop = 0 To dtInvDtl.Rows.Count - 1
                dtInvDtl.Rows(intLoop).Item("SrNo") = intLoop

                ' Build container list for selected MasterBL
                If (Trim(dtInvDtl.Rows(intLoop).Item("HAWBNo")) = Request("txtMasterBL")) Then
                    If Not ContainerList.ContainsKey(Trim(dtInvDtl.Rows(intLoop).Item("ContainerNo"))) Then
                        ContainerList.Add(dtInvDtl.Rows(intLoop).Item("ContainerNo"), dtInvDtl.Rows(intLoop).Item("ContainerNo"))
                    End If
                End If
                ' Bulit AssoList for EastEnd added by Anoop Rai on 26-04-2018
                If Not AssoList.ContainsKey(Trim(dtInvDtl.Rows(intLoop).Item("PartyName"))) Then
                    AssoList.Add(dtInvDtl.Rows(intLoop).Item("PartyName"), dtInvDtl.Rows(intLoop).Item("PartyName"))
                End If
            Next
            strContainerList = ""
            For i = 0 To ContainerList.Count - 1
                strContainerList &= IIf(strContainerList <> "", "|", "") & ContainerList.GetByIndex(i) & "~" & ContainerList.GetByIndex(i)
            Next
            Dim selectedContainer = cboContainer.SelectedValue
            FrontObject.FillDropDown(cboContainer, "--Not Selected--~0|" & strContainerList)
            cboContainer.SelectedValue = selectedContainer

            ' Fill Asso Drop Down by Anoop on 26-04-2018
            strAssoList = ""
            For i = 0 To AssoList.Count - 1
                strAssoList &= IIf(strAssoList <> "", "|", "") & AssoList.GetByIndex(i) & "~" & AssoList.GetByIndex(i)
            Next
            Dim selectAsso = cboAssoName.SelectedValue
            FrontObject.FillDropDown(cboAssoName, "--Not Selected--~0|" & strAssoList)
            cboAssoName.SelectedValue = selectAsso
            ' ===========================================================================================================

            '' Set Filter DropDown
            'If Not IsPostBack Then
            '    dtInvDtl.DefaultView.Sort = "HAWBNo"
            '    cboMasterBL.DataSource = dtInvDtl.DefaultView.ToTable(True, "HAWBNo")
            '    cboMasterBL.DataTextField = "HAWBNo"
            '    cboMasterBL.DataValueField = "HAWBNo"
            '    cboMasterBL.DataBind()
            'End If

            ' ==== Work on Paging =======================================================================================
            ' ---- Compute No. of Pages ----------------------------------------
            Dim intRemainder, startRow, EndRow As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtInvDtl.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            ' ------------------------------------------------------------------

            If Trim(strSearchPageForString) <> "" Then
                Dim drSearchPage() As DataRow

                drSearchPage = dtInvDtl.Select("InvNo = '" & Trim(Replace(strSearchPageForString, "'", "''")) & "'")

                If drSearchPage.Length > 0 Then
                    intSelectedPage = System.Math.DivRem(drSearchPage(0).Item("SrNo"), intPageSize, intRemainder)
                End If
            End If
            ' ------------------------------------------------------------------
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ============================================================================================================

            startRow = intSelectedPage * intPageSize
            EndRow = startRow + intPageSize - 1
            dblTotalCommission = 0.0 : dblTotalComputed = 0.0
            If startRow > 0 Then dblTotalCommission = Val(FrontObject.ComputeDataTable(dtInvDtl, "SUM(DNAmount)", " IsSelected > 0 AND SrNo < '" & startRow & "'"))
            If EndRow < (intTotalPages * intPageSize) - 1 Then dblTotalCommission = dblTotalCommission + Val(FrontObject.ComputeDataTable(dtInvDtl, "SUM(DNAmount)", " IsSelected > 0 AND SrNo > '" & EndRow & "'"))

            If startRow > 0 Then dblTotalComputed = Val(FrontObject.ComputeDataTable(dtInvDtl, "SUM(CalcDNAmount)", " IsSelected > 0 AND SrNo < '" & startRow & "'"))
            If EndRow < (intTotalPages * intPageSize) - 1 Then dblTotalComputed = dblTotalComputed + Val(FrontObject.ComputeDataTable(dtInvDtl, "SUM(DNAmount)", " IsSelected > 0 AND SrNo > '" & EndRow & "'"))

            'Adjust Total Value
            If Request("txtMasterBL") <> "" OrElse cboContainer.SelectedValue <> "0" Then
                Dim dblVal As Double
                dblVal = Val(dtHdr.Rows(0)("CalcDNAmount")) - Val(FrontObject.ComputeDataTable(dtInvDtl, "SUM(CalcDNAmount)", " IsSelected > 0 "))
                dblTotalComputed = dblTotalComputed + dblVal

                dblVal = Val(dtHdr.Rows(0)("DNAmount")) - Val(FrontObject.ComputeDataTable(dtInvDtl, "SUM(DNAmount)", " IsSelected > 0 "))
                dblTotalCommission = dblTotalCommission + dblVal
            End If

            LoadTaxCalculationData(strpRowID)
            blnPenaltyApplicable = IsPenaltyApplicable()
            Return True
        End Function

        Private Function IsPenaltyApplicable() As Boolean
            If Trim(strpRowID) = "" Then Return False
            If strAssoType <> "01" Then Return False
            If Val(dtHdr.Rows(0)("Penalty")) > 0 Then Return True
            Dim dsTemp As DataSet
            Dim POID, DeptID As String
            POID = "" : DeptID = ""

            Dim strqry = "Select Distinct ISNULL(POHdr.DeptID,'') As DeptID, POHdr.pRowID " & _
                " From DNDtl " & _
                " Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
                " Inner Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
                "       And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID " & _
                " Inner Join InvoiceHdr InvHdr On InvHdr.pRowID = dn.InvHdrID " & _
                " Inner Join InvoicePODtl iDtl On iDtl.InvHdrID = InvHdr.pRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = iDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Where DNHdr.pRowID = '" & Trim(strpRowID) & "' /*And POHdr.DeptID IS NOT NULL*/" & _
                " Order by DeptID"
            Dim ds = CommonFxn.GetData(strqry)

            For i = 0 To ds.Tables(0).Rows.Count - 1
                If DeptID = ds.Tables(0).Rows(i)("DeptID") OrElse DeptID = "" Then
                    POID = POID & IIf(POID <> "", ",", "") & ds.Tables(0).Rows(i)("pRowID")
                Else
                    strqry = "Exec CheckPenalty @AssoID = '" & strAssoID & "', @DeptID = '" & Trim(DeptID) & "', @CommissionNoteID = '" & Trim(strpRowID) & "', @POIDs = '" & POID & "'"
                    dsTemp = CommonFxn.GetData(strqry)
                    If dsTemp.Tables(0).Rows.Count > 0 Then
                        If Val(dsTemp.Tables(0).Rows(0)(0)) > 0 Then blnPenaltyApplicable = True
                    End If
                    POID = ds.Tables(0).Rows(i)("pRowID")
                End If
                DeptID = ds.Tables(0).Rows(i)("DeptID")
            Next

            ' For Last Record
            If POID <> "" AndAlso DeptID <> "" Then
                strqry = "Exec CheckPenalty @AssoID = '" & strAssoID & "', @DeptID = '" & Trim(DeptID) & "', @CommissionNoteID = '" & Trim(strpRowID) & "', @POIDs = '" & POID & "'"
                dsTemp = CommonFxn.GetData(strqry)
                If dsTemp.Tables(0).Rows.Count > 0 Then
                    If Val(dsTemp.Tables(0).Rows(0)(0)) > 0 Then blnPenaltyApplicable = True
                End If
            End If

            IsPenaltyApplicable = blnPenaltyApplicable
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayInvoiceDetails()
            Dim strValue = ""
            ' -- Work on Paging ------------------------------------------------
            Dim intStartRow, intLastRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            intLastRow = ((intSelectedPage + 1) * intPageSize) - 1
            If intLastRow >= dtInvDtl.Rows.Count - 1 Then intLastRow = dtInvDtl.Rows.Count - 1
            ' ------------------------------------------------------------------

            '======== Column Heading ======================================================================
            '-------- Table Caption -------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='" & IIf(blnSoneModification, (16 + IIf(blnShowClaim, 2, 0)) + 1, (16 + IIf(blnShowClaim, 2, 0))) & "' class='BorderLeftSilver BorderTopSilver BorderBottomWhite'>")
            Response.Write("<a id='InvoiceDetail' class='questext Bold SmallCaps' href='#Top'>Invoice Details </a></td>")
            '------------------------------------------------------------------

            ' -- Work on Paging ------------------------------------------------           
            Response.Write("<td colspan='5' align='Left' class='BorderTopSilver  BorderRightSilver BorderBottomWhite'>")
            strValue = IIf(btnSubmit.Visible, btnSubmitPaging.ClientID, btnPageReload.ClientID)
            Response.Write("<a href='javascript:GoToPageByID(0, " & intTotalPages & ", " & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & "Invoice No." & Chr(34) & ")' class='AncHomePage XXSmall'>")
            Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & " </a>&nbsp;")

            If intTotalPages > 0 Then
                If intSelectedPage > 0 Then
                    Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & "Invoice No." & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px;' />")
                End If

                If intSelectedPage < intTotalPages - 1 Then
                    Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & "Invoice No." & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px;' />")
                End If

            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            '-------- Row 1 ---------------------------------------------------
            Response.Write("<tr height='18'>")
            Response.Write("<td align='center' width='48%' colspan='8' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderBottomWhite Bold XXSmall'>Invoice Details</td>")
            Response.Write("<td align='center' width='22%' colspan='7' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Shipment Details</td>")
            Response.Write("<td align='center' width='30%' colspan='" & (6 + IIf(blnSoneModification, IIf(blnShowClaim, 2, 0) + 1, IIf(blnShowClaim, 2, 0))) & "' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>Commission Details</td>")
            Response.Write("</tr>")
            '------------------------------------------------------------------

            '-------- Row 2 ---------------------------------------------------
            Response.Write("<tr height='18'>")
            Response.Write("<td align='center' width='1%' align='center' valign='middle' class='silver BorderLeftSilver BorderBottomSilver Bold XXSmall'>")
            Response.Write("<input type=checkbox id='chkAllInvoice' name='chkAllInvoice' value='1' " & IIf(intMode > 0, " onclick='SelectAllInvoice()' ", " disabled ") & " />")
            Response.Write("</td>")
            Response.Write("<td align='center' colspan='2' width='9%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~71~71")) & "&nbsp;</td>")
            Response.Write("<td align='center' width='4%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Date</td>")
            Response.Write("<td align='center' colspan='2' width='10%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Invoice Amount</td>")
            Response.Write("<td align='center' width='18%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>" & IIf(strAssoType = "02", "Customer", "Vendor") & "</td>")
            Response.Write("<td align='center' width='6%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>L R</td>")

            Response.Write("<td align='center' width='4%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~20~06")) & "</td>")   'Chagne the Caption of FCR Numer for EastEnd by Anoop Rai on 25-04-2018
            Response.Write("<td align='center' width='4%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~20~05")) & "</td>")   'Chagne the Caption of FCR Date for EastEnd by Anoop Rai on 25-04-2018
            Response.Write("<td align='center' width='4%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>BL/AWB No.</td>")
            Response.Write("<td align='center' width='4%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>BL/AWB Date</td>")
            Response.Write("<td align='center' width='4%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Container No.</td>")
            Response.Write("<td align='center' width='4%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Sailed-out</td>")
            Response.Write("<td align='center' width='8%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Vessel</td>")

            Response.Write("<td align='center' colspan='2' width='8%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>As per Invoice</td>")
            Response.Write("<td align='center' width='4%'  valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>")
            Response.Write("<a class='questext XXSmall' id='ancConvRate' " & IIf(intMode > 0, "href='javascript:FeedCurrencyConversion()'", "") & " >")
            Response.Write("Conv. To " & Trim(cboCurrency.SelectedItem.Text) & "</a>")
            If intMode > 0 Then Response.Write("&nbsp;<img style='cursor: pointer' alt='Enter Currency Conversion' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif' onclick='javascript:FeedCurrencyConversion()' />")
            Response.Write("</td>")

            Response.Write("<td align='center' width='6%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Computed</td>")
            Response.Write("<td align='center' width='6%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Billed")
            If intMode > 0 Then
                Response.Write("<br /><input type=checkbox id='chkAutoCompute' name='chkAutoCompute' value='1' " & IIf(dtHdr.Rows(0).Item("AutoCompute") > 0, " checked ", "") & " onclick='AutoComputeCommission()' />")
            End If
            Response.Write("</td>")
            If blnShowClaim Then Response.Write("<td align='center' colspan='2' width='5%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Claims<br />Settled</td>")
            Response.Write("<td align='center' width='4%' valign='middle' class='silver BorderRightSilver BorderBottomSilver Bold XXSmall'>Received-T-D</td>")
            If blnSoneModification Then Response.Write("<td align='center' width='4%' valign='middle' class='silver BorderRightSilver BorderBottomSilver Bold XXSmall'>Design Charge</td>")
            Response.Write("</tr>")
            '------------------------------------------------------------------
            '==============================================================================================

            Dim i, intCount As Integer
            Dim strAnchorString, strAnchorAWBEntry, strAnchorVesselEntry As String
            Dim dblCalcDNAmount, dblDNAmount As Double
            dblCalcDNAmount = 0 : dblDNAmount = 0 : intCount = 0
            For i = intStartRow To intLastRow
                strAnchorString = "javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & Chr(34) & ")"
                strAnchorAWBEntry = "javascript:CallForm(" & Chr(34) & "AWB" & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(i).Item("VesselID")) & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(i).Item("AWBID")) & Chr(34) & ")"
                strAnchorVesselEntry = "javascript:CallForm(" & Chr(34) & "VESSEL" & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(i).Item("VesselID")) & Chr(34) & ")"

                If strSearchPageForString <> "" AndAlso Trim(dtInvDtl.Rows(i).Item("InvNo")) = strSearchPageForString Then
                    Response.Write("<tr class='Bold'>")
                Else
                    Response.Write("<tr>")
                End If

                ' Checkbox
                Response.Write("<td width='1%' align='center' valign='top' class='BorderLeftSilver BorderTop questext2'>")
                Response.Write("<input type=checkbox id='chkInvoice' name='chkInvoice' value='1' " _
                    & " " & IIf((intMode > 0 And Val(dtInvDtl.Rows(i).Item("RecdTD")) <= 0 And Val(dtInvDtl.Rows(i).Item("ClaimSettled")) <= 0), " onclick='SelectInvoice(" & intCount & ")' ", " disabled ") _
                    & " " & IIf(Trim(dtInvDtl.Rows(i).Item("IsSelected")) < 1, "", "checked") & " />")

                Response.Write("</td>")

                ' Invoice No.
                Response.Write("<td width='8%' align='left' valign='top' class='BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(dtInvDtl.Rows(i).Item("InvNo")) & "</a>&nbsp;</td>")

                Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questext' href='javascript:ShowPOItemDetails(" & Chr(34) & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & Chr(34) & ", -1)'>+</a></td>")

                ' Invoice Date
                Response.Write("<td nowrap width='4%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(i).Item("InvDt"), intDtFormat, True, False) & "</a>&nbsp;</td>")

                ' Invoice Currency for Invoice Amount
                Response.Write("<td nowrap width='2%' align='right' valign='top' class='BorderTop questext2'>&nbsp;" & Trim(dtInvDtl.Rows(i).Item("CurrencyDescr")) & "</td>")

                ' Invoice Amount
                Response.Write("<td nowrap width='8%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Format(dtInvDtl.Rows(i).Item("InvAmount"), "##,##0.00") & "</a>&nbsp;</td>")

                ' Party Name
                Response.Write("<td width='18%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(dtInvDtl.Rows(i).Item("PartyName")) & "</a>&nbsp;</td>")

                ' Invoice LR
                Response.Write("<td width='6%' align='left' valign='top' class='BorderRightSilver BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(dtInvDtl.Rows(i).Item("LR")) & "</a>&nbsp;</td>")

                ' FCR No.
                Response.Write("<td width='6%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(dtInvDtl.Rows(i).Item("FCRNo")) & "</a>&nbsp;</td>")

                ' FCR Date
                Response.Write("<td nowrap width='4%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & IIf(IsDBNull(dtInvDtl.Rows(i).Item("FCRDate")), "", CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(i).Item("FCRDate"), intDtFormat, True, False)) & "</a>&nbsp;</td>")

                ' BL/AWB No.
                Response.Write("<td width='6%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorAWBEntry & "'>" & Trim(dtInvDtl.Rows(i).Item("AWBNo")) & "</a>&nbsp;</td>")

                ' BL/AWB Date
                Response.Write("<td nowrap width='4%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorAWBEntry & "'>" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(i).Item("AWBDate"), intDtFormat, True, False) & "</a>&nbsp;</td>")

                ' Container No.
                Response.Write("<td width='4%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorVesselEntry & "'>" & Trim(dtInvDtl.Rows(i).Item("ContainerNo")) & "</a>&nbsp;</td>")

                ' Sailed-out
                Response.Write("<td nowrap width='4%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorVesselEntry & "'>")
                If Not IsDBNull(dtInvDtl.Rows(i).Item("ActETD")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(i).Item("ActETD"), intDtFormat, True, False))
                ElseIf Not IsDBNull(dtInvDtl.Rows(i).Item("ETD")) Then
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(i).Item("ETD"), intDtFormat, True, False) & "<sup class='ErrorMessage'>*</sup>")
                End If
                Response.Write("</a>&nbsp;</td>")

                ' Vessel
                Response.Write("<td width='8%' align='left' valign='top' class='BorderRightSilver BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorVesselEntry & "'>" & Trim(dtInvDtl.Rows(i).Item("VesselDescr")) & "</a>&nbsp;</td>")

                ' Invoice Currency for Commission Amount as per Invoice
                Response.Write("<td nowrap width='2%' align='right' valign='top' class='BorderTop questext2'>&nbsp;" & Trim(dtInvDtl.Rows(i).Item("CurrencyDescr")) & "</td>")

                ' Commission Amount as per Invoice
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' id='txtDtlCommissionAmount' name='txtDtlCommissionAmount' value='" & Format(dtInvDtl.Rows(i).Item("CommissionAmount"), "0.00") & "' readOnly class='InputNoBorder questext2' style='width:50px;text-align:right' />")
                Response.Write("</td>")

                ' Currency Conversion
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='hidden' id='hdCurrConv' name='hdCurrConv' value='" & Math.Round(Convert.ToDouble(dtInvDtl.Rows(i).Item("CurrConv")), 2).ToString() & "' />")
                Response.Write("<input type='hidden' id='txtDtlRowID' name='txtDtlRowID' value='" & Trim(dtInvDtl.Rows(i).Item("pRowID")) & "' />")
                Response.Write("<input type='hidden' id='txtDtlInvID' name='txtDtlInvID' value='" & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & "' />")
                Response.Write("<input type='hidden' id='txtDtlCurrencyID' name='txtDtlCurrencyID' value='" & Trim(dtInvDtl.Rows(i).Item("CurrencyID")) & "' />")
                Response.Write("<input type='hidden' id='txtDtlCurrencyDescr' name='txtDtlCurrencyDescr' value='" & Trim(dtInvDtl.Rows(i).Item("CurrencyDescr")) & "' />")
                Response.Write("<input type='hidden' id='hdDivPage' name='hdDivPage' value='" & IIf(Trim(dtHdr.Rows(0)("DivisionCode")) = "DC", Trim(dtInvDtl.Rows(i).Item("DCPage")), IIf(Trim(dtHdr.Rows(0)("DivisionCode")) = "PM", dtInvDtl.Rows(i).Item("PMPage"), "100")) & "' />")
                Response.Write("<input type='text' id='txtDtlCurrConv' name='txtDtlCurrConv' value='" & Format(dtInvDtl.Rows(i).Item("CurrConv"), "0.00") & "' readOnly class='InputNoBorder questext2' style='width:100%;text-align:right; " & IIf(dtInvDtl.Rows(i).Item("IsSelected") < 1, "visibility:hidden", "") & "' />")
                Response.Write("</td>")

                ' Computed Commission Amount
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' id='txtDtlCalcDNAmount' name='txtDtlCalcDNAmount' value='" & Format(dtInvDtl.Rows(i).Item("CalcDNAmount"), "0.00") & "' readOnly class='InputNoBorder questext2' style='width:40px;text-align:right; " & IIf(dtInvDtl.Rows(i).Item("IsSelected") < 1, "visibility:hidden", "") & "' />")
                Response.Write("</td>")

                ' Billed Amount
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='yellow BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' id='txtDtlDNAmount_" & i & "' name='txtDtlDNAmount' value='" & Format(dtInvDtl.Rows(i).Item("DNAmount"), "0.00") & "' " & IIf(intMode > 0 And dtHdr.Rows(0).Item("AutoCompute") < 1 And dtInvDtl.Rows(i).Item("RecdTD") <= 0, " ", " readOnly ") & " onchange='javascript:CalcTotalCalcDNAmount()' class='InputNoBorder yellow questext2' style='width:50px;text-align:right; " & IIf(dtInvDtl.Rows(i).Item("IsSelected") < 1, "visibility:hidden", "") & "' />")
                Response.Write("</td>")

                If blnShowClaim Then ' Claims Settled
                    Response.Write("<td nowrap width='4%' align='right' valign='top' class='BorderTop questext2'>")
                    strAnchorString = "onclick='javascript:CallForm(" & Chr(34) & "CLMNAV" & Chr(34) & ", " & Chr(34) & dtInvDtl.Rows(i).Item("pRowID") & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")'"
                    Response.Write("<input type='text' id='txtDtlClaimSettledAmount' name='txtDtlClaimSettledAmount' " _
                        & " value='" & IIf(dtInvDtl.Rows(i).Item("ClaimSettled") > 0, Format(dtInvDtl.Rows(i).Item("ClaimSettled"), "0.00"), "") & "' " _
                        & " readOnly class='InputNoBorder questext2' " _
                        & " style='width:100%;text-align:right; " & IIf(dtInvDtl.Rows(i).Item("IsSelected") < 1, "visibility:hidden", "") & ";" & IIf(dtInvDtl.Rows(i).Item("ClaimSettled") > 0, "cursor:pointer", "") & "' " _
                        & " " & IIf(dtInvDtl.Rows(i).Item("ClaimSettled") > 0, strAnchorString, "") & " />")
                    Response.Write("</td>")

                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("<img style='cursor: pointer; " & IIf(dtInvDtl.Rows(i).Item("IsSelected") < 1 Or Trim(dtInvDtl.Rows(i).Item("pRowID")) = "", "visibility:hidden", "") & "' alt='Adjust Claims' " _
                        & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/add.gif' " _
                        & " name='imgClaimSettleAdd' id='imgClaimSettleAdd' onclick='javascript:SelectClaimSettle_Help(" & Chr(34) & Trim(dtInvDtl.Rows(i).Item("pRowID")) & Chr(34) & ")' />")
                    Response.Write("</td>")
                End If

                ' Recd-T-D
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRightSilver BorderTop questext2'>")
                Response.Write("<input type='text' id='txtDtlRecdTD' name='txtDtlRecdTD' value='" & IIf(dtInvDtl.Rows(i).Item("RecdTD") > 0, Format(dtInvDtl.Rows(i).Item("RecdTD"), "0.00"), "") & "' " _
                    & " readOnly class='InputNoBorder questext2' style='width:100%;text-align:right; " & IIf(dtInvDtl.Rows(i).Item("IsSelected") < 1, "visibility:hidden", "") & "' />")
                Response.Write("</td>")

                If blnSoneModification Then
                    'Design Charge
                    Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRightSilver BorderTop questext2'>")
                    Response.Write("<input type='text' id='txtDesignCharge' name='txtDesignCharge' value='0' " _
                        & " readOnly class='InputNoBorder questext2' style='width:100%;text-align:right; ' />")
                    Response.Write("</td>")
                End If

                dblCalcDNAmount += dtInvDtl.Rows(i).Item("CalcDNAmount") : dblDNAmount += dtInvDtl.Rows(i).Item("DNAmount")
                Response.Write("</tr>")

                '-------- Print PO & Item Details ---------------------------------
                Response.Write("<tr id='trPODtlRow" & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & "' style='display: none'>")
                Response.Write("<td width='1%' align='center' valign='top' class='BorderLeftSilver questext2'>&nbsp;</td>")
                Response.Write("<td colspan='7' width='53%' align='left' valign='top' class='BorderRightSilver questext2'>")
                DisplayPOItemDetails(dtInvDtl.Rows(i).Item("InvHdrID"))
                Response.Write("</td>")

                ' Vessel
                Response.Write("<td width='6%' align='left' valign='top' class='BorderRight questext2'>&nbsp;</td>")
                Response.Write("<td nowrap width='4%' align='left' valign='top' class='BorderRight questext2'>&nbsp;</td>")
                Response.Write("<td width='4%' align='left' valign='top' class='BorderRight questext2'>&nbsp;</td>")
                Response.Write("<td nowrap width='4%' align='left' valign='top' class='BorderRight questext2'>&nbsp;</td>")
                Response.Write("<td width='8%' align='left' valign='top' class='BorderRightSilver questext2'>&nbsp;</td>")

                ' Amount
                Response.Write("<td nowrap width='2%' align='right' valign='top' class='questext2'>&nbsp;</td>")
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight questext2'>&nbsp;</td>")
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight questext2'>&nbsp;</td>")
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight questext2'>&nbsp;</td>")
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='yellow BorderRight questext2'>&nbsp;</td>")
                If blnShowClaim Then Response.Write("<td nowrap width='4%' align='right' valign='top' class='questext2'>&nbsp;</td>")
                If blnShowClaim Then Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRight questext2'>&nbsp;</td>")
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRightSilver questext2'>&nbsp;</td>")

                Response.Write("</tr>")
                '------------------------------------------------------------------
                intCount += 1
            Next
            '==============================================================================================

            '-------- Total Band ----------------------------------------------
            Response.Write("<tr class='silver Bold'>")
            Response.Write("<td width='82%' colspan='15' align='left' valign='middle' class='BorderLeftSilver  BorderTop BorderBottomSilver questext2'>&nbsp;&nbsp;")
            If blnShowClaim And Val(dtHdr.Rows(0).Item("AssociateTypeID")) = 1 Then
                Response.Write("Claims Pending to Settle&nbsp;=&nbsp;")
                If Val(dtHdr.Rows(0).Item("ClaimPending2Settled")) > 0 Then
                    strAnchorString = "setDefValue=025||1/4/2000|" & CommonFxn.DateCheck.DateToString(Now, intDtFormat) & "|||||||||||||||||||||0|11|0|||||||||||||||||||||||||||||||||||1||||||||||||||||||||" & dtHdr.Rows(0).Item("AssoID") & "|||||"
                    strAnchorString = "javascript:CallForm(" & Chr(34) & "REPORT" & Chr(34) & ", " & Chr(34) & "025" & Chr(34) & ", " & Chr(34) & strAnchorString & Chr(34) & ", " & Chr(34) & "401057000" & Chr(34) & ")"
                    Response.Write("<a href='" & strAnchorString & "' class='ErrorMessage Bold'>" & Format(dtHdr.Rows(0).Item("ClaimPending2Settled"), "##,##0.00") & "</a>")
                Else : Response.Write("NIL")
                End If
            End If
            Response.Write("&nbsp;</td>")

            ' Penalty
            If blnCommissionSetting AndAlso blnPenaltyApplicable Then
                Response.Write("<td nowrap align='left' colspan='3' valign='top' class='BorderTop BorderRightWhite BorderBottomSilver questext2 Bold'>Penalty&nbsp;=&nbsp;")
                Response.Write("<input type='text' id='txtPenalty' name='txtPenalty' value='" & Format(Val(dtHdr.Rows(0).Item("Penalty")), "0.00") & "' onchange=javascript:CalcTotalCalcDNAmount() class='InputBorder silver questext2 Bold' style='width:70px;text-align:right' />")
                Response.Write("</td>")
            Else
                Response.Write("<td class='BorderTop BorderRightWhite BorderBottomSilver' colspan='3'></td>")
            End If

            ' Computed Commission Amount
            Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRightWhite BorderTop BorderBottomSilver questext2'>")
            Response.Write("<input type='text' id='txtDtlTotalCalcDNAmount' name='txtDtlTotalCalcDNAmount' value='" & Format(dblCalcDNAmount + dblTotalComputed, "0.00") & "' readOnly class='InputNoBorder silver questext2 Bold' style='width:100%;text-align:right' />")
            Response.Write("</td>")

            ' Billed Amount
            Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRightWhite BorderTop BorderBottomSilver questext2'>")
            Response.Write("<input type='text' id='txtDtlTotalDNAmount' name='txtDtlTotalDNAmount' value='" & Format(dblDNAmount + dblTotalCommission + (((dblDNAmount + dblTotalCommission) * Val(dtHdr.Rows(0).Item("Penalty"))) / 100), "0.0000") & "' readOnly class='InputNoBorder silver questext2 Bold' style='width:100%;text-align:right' />")
            Response.Write("</td>")

            If blnShowClaim Then ' Claims Settled
                Response.Write("<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderBottomSilver questext2'>")
                Response.Write("<input type='text' id='txtDtlTotalClaimSettledAmount' name='txtDtlTotalClaimSettledAmount' value='" & IIf(dtHdr.Rows(0).Item("ClaimSettled") > 0, Format(dtHdr.Rows(0).Item("ClaimSettled"), "0.00"), "") & "' readOnly class='InputNoBorder silver questext2 Bold' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRightWhite BorderTop BorderBottomSilver questext2'>&nbsp;</td>")
            End If

            ' Recd-T-D
            Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRightSilver BorderTop BorderBottomSilver questext2'>")
            Response.Write("<input type='text' id='txtReceivedTD' name='txtReceivedTD' value='" & IIf(dtHdr.Rows(0).Item("ReceivedTD") > 0, Format(dtHdr.Rows(0).Item("ReceivedTD"), "0.00"), "") & "' readOnly class='InputNoBorder silver questext2 Bold' style='width:100%;text-align:right' />")
            Response.Write("</td>")

            If blnSoneModification Then
                'Design Charge
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRightSilver BorderTop BorderBottomSilver questext2'>")
                Response.Write("<input type='text' id='txtTotalDC' name='txtTotalDC' value='' readOnly class='InputNoBorder silver questext2 Bold' style='width:100%;text-align:right' />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '------------------------------------------------------------------


            Response.Write(" <tr><td class='NinePX' colspan='" & (21 + IIf(blnShowClaim, 2, 0)) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Private Sub DisplayPOItemDetails(ByVal strInvHdrID As String)
            Dim dtPODtl As DataTable
            Dim iLoop As Integer
            Dim dblFinalComm As Double
            Dim strDeptID As String
            dblFinalComm = 0
            '-------- Load PO Details -----------------------------------------
            strQry = " Select POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                "  POHdr.IIPONo, POHdr.pRowID As POID, POHdr.Status as POStatus, POItemHdr.CustomerItemRef, POItemHdr.VendorItemRef, ISNULL(SetItem.ItemNo,'') As ItemNo, " & _
                " POItemHdr.pRowID As POItemHdrID, POItemHdr.Status as ItemStatus, " & _
                " " & IIf(Val(strAssoType) = 2, "POItemHdr.CommissionVendorPage", "POItemHdr.CommissionCustomerPage") & " As CommissionPage, " & _
                " " & IIf(Val(strAssoType) = 2, "ISNULL(POItemHdr.VendorComAmtType,0)", "ISNULL(POItemHdr.CustomerComAmtType,0)") & " As CommissionType, " & _
                " iDtl.ShippedQty, ISNULL(umMR.UserName,'') As MRName, ISNULL(gdDept.MainDescr,'') As DeptName, " & _
                " VisitCount = dbo.GetVisitCount(iDtl.InvHdrID,POHdr.pRowID), " & _
                " ISNULL(dbo.GetCommissionPercentage(POHdr.pRowID,0),9) As CommSettingType, " & _
                " ISNULL(POItemHdr.DCPage,ISNULL(asso.DCPage,0)) As DCPage, ISNULL(POItemHdr.PMPage,ISNULL(asso.PMPage,0)) As PMPage" & _
                " " & _
                " From InvoicePODtl iDtl " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = iDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Left Join AssoHeader asso On asso.pRowID = POHdr.CustomerID " & _
                " Left Join ItemMst SetItem On SetItem.pRowID = POItemHdr.ItemID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = '01' And BuyDept.AssoID = POHdr.CustomerID And BuyDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = BuyDept.DeptID " & _
                " Where iDtl.InvHdrID = '" & strInvHdrID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtPODtl = DataSet.Tables(0)
            '------------------------------------------------------------------

            '-------- Display Header ------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>")
            Response.Write("<a class='questext' href='javascript:ShowPOItemDetails(" & Chr(34) & Trim(strInvHdrID) & Chr(34) & ", 0)'>x</a>")
            Response.Write("</td>")
            Response.Write("<td width='19%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>PO No.</td>")
            Response.Write("<td width='20%' colspan='2' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Item<br />Reference</td>")
            Response.Write("<td width='10%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Shipped<br />Qty</td>")
            Response.Write("<td width='2%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Commission<br />%age/Amt.</td>")
            If blnCommissionSetting Then
                Response.Write("<td nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Visit Count</td>")
            End If
            If CommonFxn.GetValidationValue("111") > 0 Then
                Response.Write("<td nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>DC %</td>")
                Response.Write("<td nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>PM %</td>")
            End If
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>M R</td>")
            Response.Write("<td width='28%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRight'>Department</td>")
            Response.Write("</tr>")
            '------------------------------------------------------------------

            '-------- Display Column Heading ----------------------------------
            '------------------------------------------------------------------
            Dim strLastPONo, strPONo, strItemRef, strPOStatus, strItemStatus, strValue1, strValue2 As String
            strLastPONo = ""
            '-------- Display PO Details --------------------------------------
            For iLoop = 0 To dtPODtl.Rows.Count - 1

                strPOStatus = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                strValue1 = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                strItemStatus = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop).Item("ItemStatus")))
                strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                strPONo = IIf(Trim(dtPODtl.Rows(iLoop).Item("BuyerPONo")) <> "", Trim(dtPODtl.Rows(iLoop).Item("BuyerPONo")), Trim(dtPODtl.Rows(iLoop).Item("IIPONo")))
                strItemRef = Trim(dtPODtl.Rows(iLoop).Item("CustomerItemRef"))
                'If Trim(strItemRef) = "" Then strItemRef = FrontObject.removeZeros(Trim(dtPODtl.Rows(iLoop).Item("ItemNo")), 2)
                If Trim(strItemRef) = "" Then
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItemRef = Trim(dtPODtl.Rows(iLoop).Item("ItemNo"))
                    Else
                        strItemRef = FrontObject.removeZeros(Trim(dtPODtl.Rows(iLoop).Item("ItemNo")), 2)
                    End If
                End If
                Response.Write("<tr>")
                ' PO Status
                Response.Write("<td width='1%' align='left' valign='top' class='BorderLeft " & IIf(strLastPONo <> strPONo, "BorderTop", "") & " questext2'>")
                If strLastPONo <> strPONo And Trim(strPOStatus) <> "" Then
                    Response.Write("<img src='" & strPOStatus & "' title='" & strValue1 & "' alt='" & strValue1 & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                Response.Write("<td width='19%' align='left' valign='top' class='BorderRight " & IIf(strLastPONo <> strPONo, "BorderTop", "") & " questext2'>")
                If strLastPONo <> strPONo Then
                    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop).Item("POID") & Chr(34) & ", " & Chr(34) & "301015000" & Chr(34) & ")' class='questext'>" & strPONo & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Item Reference
                Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderTop questext2'>")
                If Trim(strItemStatus) <> "" Then
                    Response.Write("<img src='" & strItemStatus & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                Response.Write("<td width='19%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop).Item("POItemHdrID") & Chr(34) & ", " & Chr(34) & "301015000" & Chr(34) & ")' class='questext'>")
                Response.Write(strItemRef)
                Response.Write("</a>&nbsp;</td>")

                Response.Write("<td width='10%' nowrap align='right' valign='top' class='BorderRight BorderTop questext2 questext2'>")
                Response.Write("&nbsp;" & Format(dtPODtl.Rows(iLoop).Item("ShippedQty"), "##,##0") & "</td>")

                Response.Write("<td nowrap width='2%' align='center' valign='top' class='yellow BorderRight BorderTop questext2 questext2'>")
                Response.Write("<input type='hidden' id='hdPOInvoiceHeaderID' name='hdPOInvoiceHeaderID' value='" & Trim(strInvHdrID) & "' />")
                Response.Write("<input type='hidden' id='hdPOItemHeaderID' name='hdPOItemHeaderID' value='" & Trim(dtPODtl.Rows(iLoop).Item("POItemHdrID")) & "' />")
                Response.Write("<input type='hidden' id='hdPOCommissionPage' name='hdPOCommissionPage' value='" & Format(dtPODtl.Rows(iLoop).Item("CommissionPage"), "0.00##") & "' />")
                Response.Write("<input type='text' id='txtPOCommissionPage' name='txtPOCommissionPage' value='" & Format(dtPODtl.Rows(iLoop).Item("CommissionPage"), "0.00##") & "' " _
                    & " " & IIf(intMode > 0, "", " readOnly ") & " class='InputNoBorder yellow questext2' style='width:60px;text-align:right;' />&nbsp;" & IIf(Val(dtPODtl.Rows(iLoop)("CommissionType")) > 0, "", "%") & "")
                Response.Write("</td>")

                If blnCommissionSetting Then
                    Dim commSetting, arr() As String
                    commSetting = dtPODtl.Rows(iLoop).Item("CommSettingType")
                    If commSetting <> "" Then
                        arr = Split(commSetting, "|")
                        If arr.Length > 2 Then
                            commSetting = Trim(arr(2))
                        Else : commSetting = ""
                        End If
                    End If

                    Response.Write("<td nowrap align='center' valign='top' class='BorderRight " & IIf(strLastPONo <> strPONo, "BorderTop", "") & " questext2'>")
                    If strLastPONo <> strPONo Then
                        Response.Write("" & IIf(commSetting = "0", Trim(dtPODtl.Rows(iLoop).Item("VisitCount")), "N/A") & "&nbsp;</td>")
                    End If
                    Response.Write("</td>")
                End If

                If CommonFxn.GetValidationValue("111") > 0 Then
                    Response.Write("<td width='20%' align='center' valign='top' class='BorderRight BorderTop questext2 questext2'>")
                    Response.Write("" & Trim(dtPODtl.Rows(iLoop).Item("DCPage")) & "&nbsp;</td>")
                    Response.Write("<td width='20%' align='center' valign='top' class='BorderRight BorderTop questext2 questext2'>")
                    Response.Write("" & Trim(dtPODtl.Rows(iLoop).Item("PMPage")) & "&nbsp;</td>")
                End If

                Response.Write("<td width='20%' align='left' valign='top' class='BorderRight BorderTop questext2 questext2'>")
                Response.Write("" & Trim(dtPODtl.Rows(iLoop).Item("MRName")) & "&nbsp;</td>")

                Response.Write("<td width='28%' align='left' valign='top' class='BorderRight BorderTop questext2 questext2'>")
                Response.Write("" & Trim(dtPODtl.Rows(iLoop).Item("DeptName")) & "&nbsp;</td>")

                Response.Write("</tr>")

                strLastPONo = strPONo
            Next
            '------------------------------------------------------------------
            Response.Write("<tr><td colspan='" & 8 + IIf(blnCommissionSetting, 1, 0) + IIf(CommonFxn.GetValidationValue("111") > 0, 2, 0) & "' class='FourPX BorderTop'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCurrencyConversionRate(ByVal strInvCurrID As String, ByVal strDNCurrID As String) As String
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            GetCurrencyConversionRate = Format(POFxn.GetCurrencyConversionRate(strInvCurrID, strDNCurrID), "0.00##")
        End Function
#End Region

#Region " Save Data "
        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick, btnSubmitPaging.ServerClick
            Dim blnHdrDirty, blnDtlDirty As Boolean
            Dim strDtlProwID As String
            strDtlProwID = ""
            Dim drSearch() As DataRow

            If Val(Request("hdSelectedInvoice")) = 0 Then
                If UCase(sender.id) = "BTNSUBMITPAGING" Then
                    If intSelectedPage = 0 Then
                        ErrorCode2Msg("")
                        LoadDataTables()
                        blnRefresh = True
                        Exit Sub
                    Else
                        drSearch = dtInvDtl.Select("IsSelected > 0 AND SrNo < '" & intPageSize & "' ")
                        If drSearch.Length < 1 Then
                            ErrorCode2Msg("")
                            LoadDataTables()
                            blnRefresh = True
                            Exit Sub
                        End If
                    End If
                Else
                    If intSelectedPage = 0 Then
                        ErrorCode2Msg("Please select at least ONE invoice.")
                        Exit Sub
                    Else
                        drSearch = dtInvDtl.Select("IsSelected > 0 AND SrNo < '" & intPageSize & "' ")
                        If drSearch.Length < 1 Then
                            ErrorCode2Msg("Please select at least ONE invoice.")
                            Exit Sub
                        End If
                    End If

                End If
            End If

            ' -- Get Form Values to Datatables ----------------------------------------
            blnHdrDirty = GetDebitHeader()
            blnDtlDirty = GetDebitDetails()
            ' -------------------------------------------------------------------------

            ' -- Server Side Validation -----------------------------------------------
            If blnHdrDirty Then
                If CommonFxn.CodeGenerationLogic.IsFeedable("81") Then
                    strQry = " Select pRowID From DNHdr " & _
                        " Where pRowID <> '" & strpRowID & "' " & _
                        "       And CompanyID " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", " is null", " = '" & dtHdr.Rows(0).Item("CompanyID") & "'") & " " & _
                        "       And FinYearID " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", " is null", " = '" & dtHdr.Rows(0).Item("FinYearID") & "'") & " " & _
                        "       And DNNo = '" & Replace(dtHdr.Rows(0).Item("DNNo"), "'", "''") & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count > 0 Then
                        ErrorCode2Msg("Duplicate " & strDNNoCaption & "!")
                        Exit Sub
                    End If
                End If
            End If
            ' -------------------------------------------------------------------------

            '======== Save Data ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' -- Save Debit Note Header ---------------Save_TaxCalculation--------------------------------
            If Trim(strpRowID) = "" Then
                strpRowID = CommonFxn.GenerateNewID("DNHdr")
                If Trim(dtHdr.Rows(0).Item("DNNo")) = "" Then dtHdr.Rows(0).Item("DNNo") = FrontObject.removeZeros(strpRowID, 3)
                strQry = "Insert into DNHdr ( pRowID, LocID, DNNo, DNRefNo, FinYearID, DNDt, DNDueDt, MonthID, WeekID, DNAmount, DNRemarks, AutoCompute, " & _
                        " AssociateTypeID, AssoID, CurrencyID, AssoContactID,AssoFinanceID, AssoAddressID,AssoShipToID, DepartmentID,CompanyID,BankID, " & _
                        " recEnable, recDirty, recAddUser, recAddDt, recUser, recDt,LogFileName,TaxAmount,NetAmount,CommissionSettingPenaltyPage )" & _
                        " values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("DNNo")), "'", "''") & "' ," & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("DNRefNo")), "'", "''") & "' ," & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("FinYearID")) & "'") & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt"), intDtFormat), intDtFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDueDt"), intDtFormat), intDtFormat) & ", " & _
                        " DatePart(mm, " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt"), intDtFormat), intDtFormat) & "), " & _
                        " DatePart(ww, " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt"), intDtFormat), intDtFormat) & "), " & _
                        " " & Math.Round(Val(dtHdr.Rows(0).Item("DNAmount")), 2) & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("DNRemarks")), "'", "''") & "', " & _
                        " " & Val(dtHdr.Rows(0).Item("AutoCompute")) & ", " & _
                        " '" & Trim(dtHdr.Rows(0).Item("AssociateTypeID")) & "', " & _
                        " '" & Trim(dtHdr.Rows(0).Item("AssoID")) & "', " & _
                        " '" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "'," & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("AssoContactID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("AssoContactID")) & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("AssoFinanceID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("AssoFinanceID")) & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("AssoAddressID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("AssoAddressID")) & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("AssoShipToID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("AssoShipToID")) & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("DepartmentID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("DepartmentID")) & "'") & ", " & _
                        " '" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("BankID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("BankID")) & "'") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "', getDate(),'" & CommonFxn.User.ID & "', getDate(),'" & hdnlogFile.Value & "'," & IIf(Val(Request("txtVPOTotalTax")) = 0, "NULL", Val(Request("txtVPOTotalTax"))) & ", " & _
                        " ' " & (Val(Request("txtVPOTotalTax")) + Val(dtHdr.Rows(0).Item("DNAmount"))) & "'," & _
                        " " & Val(dtHdr.Rows(0).Item("Penalty")) & _
                        ")"
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "DNHdr") < 0 Then
                    ErrorCode2Msg("Could not Insert the  Header Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    strpRowID = ""
                    Exit Sub
                End If
                strQry = " Update DebitNoteFileLog Set Processed=1 where pRowID='" & Trim(hdnFileLogID.Value) & "'"
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "DNHdr") < 0 Then
                    ErrorCode2Msg("Could not Update File LogDtl  !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    strpRowID = ""
                    Exit Sub
                End If
                ' -- Genrate Commission Note No. ------------------------------------------------
                If Not CommonFxn.CodeGenerationLogic.GenerateNumber("81", strpRowID) Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Generate " & Trim(strDNNoCaption) & "!")
                    strpRowID = ""
                    Exit Sub
                End If
                ' -------------------------------------------------------------------------------
            ElseIf blnHdrDirty Then
                strQry = " Update DNHdr set " & _
                    " DNNo = '" & Replace(Trim(dtHdr.Rows(0).Item("DNNo")), "'", "''") & "' ," & _
                    " DNRefNo = '" & Replace(Trim(dtHdr.Rows(0).Item("DNRefNo")), "'", "''") & "' ," & _
                    " DNDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt"), intDtFormat), intDtFormat) & ", " & _
                    " MonthID = DatePart(mm, " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt"), intDtFormat), intDtFormat) & "), " & _
                    " WeekID = DatePart(ww, " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt"), intDtFormat), intDtFormat) & "), " & _
                    " FinYearID = " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("FinYearID")) & "'") & ", " & _
                    " DNDueDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDueDt"), intDtFormat), intDtFormat) & ", " & _
                    " DNAmount = " & Math.Round(Val(dtHdr.Rows(0).Item("DNAmount")), 2) & ", " & _
                    " CommissionSettingPenaltyPage =  " & Val(dtHdr.Rows(0).Item("Penalty")) & "," & _
                    " DNRemarks = '" & Replace(Trim(dtHdr.Rows(0).Item("DNRemarks")), "'", "''") & "', " & _
                    " AutoCompute = " & Val(dtHdr.Rows(0).Item("AutoCompute")) & ", " & _
                    " CurrencyID = '" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "'," & _
                    " AssoContactID = " & IIf(Trim(dtHdr.Rows(0).Item("AssoContactID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("AssoContactID")) & "'") & ", " & _
                    " AssoFinanceID = " & IIf(Trim(dtHdr.Rows(0).Item("AssoFinanceID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("AssoFinanceID")) & "'") & ", " & _
                    " AssoAddressID = " & IIf(Trim(dtHdr.Rows(0).Item("AssoAddressID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("AssoAddressID")) & "'") & ", " & _
                    " AssoShipToID = " & IIf(Trim(dtHdr.Rows(0).Item("AssoShipToID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("AssoShipToID")) & "'") & ", " & _
                    " BankID = " & IIf(Trim(dtHdr.Rows(0).Item("BankID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("BankID")) & "'") & ", " & _
                    " DepartmentID = " & IIf(Trim(dtHdr.Rows(0).Item("DepartmentID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("DepartmentID")) & "'") & ", " & _
                    " recUser='" & Trim(CommonFxn.User.ID) & "', recdt=getDate(),TaxAmount=" & IIf(Val(Request("txtVPOTotalTax")) = 0, "NULL", Val(Request("txtVPOTotalTax"))) & ",NetAmount='" & (Val(Request("txtVPOTotalTax")) + Val(dtHdr.Rows(0).Item("DNAmount"))) & "' " & _
                    " Where pRowID = '" & Trim(strpRowID) & "' "
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "DNHdr") < 0 Then
                    ErrorCode2Msg("Could not Update Header Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If

            End If
            ' -------------------------------------------------------------------------

            ' -- Save Invoice Details -------------------------------------------------
            If Not SaveDebitDetails(strpRowID) Then
                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Save Invoice Details -------------------------------------------------
            If Not SavePOItemCommissionPage() Then
                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                ErrorCode2Msg("Could not Update Commision %age!!")
                Exit Sub
            End If
            'Tax Calculation Insert Update----------------------------------------------------------By AMit
            If TaxStatus = True Then
                If Get_TaxCalculation(strpRowID) Then
                    If Not Save_TaxCalculation(strpRowID) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Save Tax Details !!")
                    End If
                End If
            End If
            'Tax Calculation Insert Update----------------------------------------------------------By AMit
            ' -------------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            '==============================================================================================
            If UCase(sender.id) = "BTNSUBMIT" Then intSelectedPage = 0
            ErrorCode2Msg("")
            LoadDataTables()
            blnRefresh = True
        End Sub
#Region " Save Taxes of Invoices"
        Private Function Get_TaxCalculation(ByVal strpRowIDHdr As String) As Boolean
            Dim A As Integer
            Dim sTaxStr, sMainArr(), sSubArr() As String
            Dim dr(), Ndr As DataRow : Dim blnDirty As Boolean
            sTaxStr = ""
            sTaxStr = Trim(Request("hdSave_" & strTaxesCalculation & ""))
            If sTaxStr = "" Then Return False
            sMainArr = Split(sTaxStr, "|")
            For A = 0 To sMainArr.Length - 1
                If sMainArr(A) = "" Then Continue For
                sSubArr = sMainArr(A).Split("~")
                If sSubArr.Length < 6 Then Continue For
                ' If sSubArr(0).ToString = "0" Then Continue For
                dr = dt_TaxCalculation.Select("Row_ID = '" & sSubArr(1) & "'")
                If dr.Length < 1 Then
                    Ndr = dt_TaxCalculation.NewRow()
                    Ndr("Row_ID") = "N_W" & A

                    Ndr("InvoiceHdrID") = strpRowIDHdr
                    Ndr("TaxHeadID") = Trim(sSubArr(2))
                    Ndr("SeqNo") = A + 1
                    Ndr("TaxFormulaType") = Val(sSubArr(3))
                    Ndr("TaxFormulaValue") = Val(sSubArr(4))
                    Ndr("TaxCalculateValue") = Val(sSubArr(5))
                    Ndr("recEnable") = Val(sSubArr(0))
                    Ndr("recDirty") = 1
                    dt_TaxCalculation.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("SeqNo") = A + 1
                    dr(0).Item("TaxFormulaType") = Val(sSubArr(3))
                    dr(0).Item("TaxFormulaValue") = Val(sSubArr(4))
                    dr(0).Item("TaxCalculateValue") = Val(sSubArr(5))
                    dr(0).Item("recEnable") = Val(sSubArr(0))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If


            Next
            dt_TaxCalculation.AcceptChanges()
            Return blnDirty
        End Function
        Private Function LoadTaxCalculationData(ByVal pRowID As String) As Boolean
            Dim strSql As String = ""
            Dim DS As DataSet

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~07~03")) > 0 AndAlso dtHdr.Rows(0)("AssociateTypeID") = "01" Then 'For Indian Inc

                If Trim(pRowID <> "") Then
                    ' Load Saved Data
                    strSql = "  Select VTax.pRowID As Row_ID, Isnull(VTax.InvoiceHdrID,'') As InvoiceHdrID, VTax.TaxHeadID, Isnull(MainDescr,'') As TaxHeadName, "
                    strSql &= " Isnull(VTax.SeqNo,0) As SeqNo, Isnull(VTax.TaxFormulaType,0) As TaxFormulaType, "
                    strSql &= " Isnull(VTax.TaxFormulaValue,0) As TaxFormulaValue, Isnull(TaxCalculateValue,0) As TaxCalculateValue, VTax.recEnable, VTax.recDirty, 0 As [Select] "
                    strSql &= " From CommisionNoteTaxCalculation VTax "
                    strSql &= " Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID "
                    strSql &= " Where "
                    strSql &= " Gen.GenID='115' And VTax.recEnable=1 "
                    strSql &= " And Isnull(VTax.InvoiceHdrID,'')='" & pRowID & "' "
                    DS = CommonFxn.GetData(strSql)
                    If Not IsNothing(DS) AndAlso DS.Tables.Count > 0 AndAlso DS.Tables(0).Rows.Count > 0 Then
                        dt_TaxCalculation = DS.Tables(0)
                        Return True
                    End If
                End If

                ' Load From Master
                strSql = " Select Distinct '' As Row_ID, '' As InvoiceHdrID, ComponentID As TaxHeadID, Isnull(GenMst.MainDescr,'') As TaxHeadName, GenMst.numVal4 As SeqNo, "
                strSql &= " ComponentFormula As TaxFormulaType, ComponentValue As TaxFormulaValue, Case When ComponentFormula = 1 Then ComponentValue Else 0 End  As TaxCalculateValue, '' recEnable, '' recDirty, 1 As [Select] "
                strSql &= " From AssoOverHead aTaxes "
                strSql &= " Inner Join GenMst On GenMst.pGenRowID = aTaxes.ComponentID And GenMst.GenID = '115' "
                strSql &= " Where aTaxes.ComponentType = 2 And aTaxes.AssoHeader_ID = '" & Trim(dtHdr.Rows(0)("AssoID")) & "' "
                If Not String.IsNullOrEmpty(Trim(dtHdr.Rows(0)("DepartmentID"))) Then
                    strSql &= "     And ISNULL(aTaxes.AssoDepartment_ID,'') = '" & Trim(dtHdr.Rows(0)("DepartmentID")) & "'"
                End If
            Else
                strSql = "  Select VTax.pRowID As Row_ID, Isnull(VTax.InvoiceHdrID,'') As InvoiceHdrID, VTax.TaxHeadID, Isnull(MainDescr,'') As TaxHeadName, "
                strSql &= " Isnull(VTax.SeqNo,0) As SeqNo, Isnull(VTax.TaxFormulaType,0) As TaxFormulaType, "
                strSql &= " Isnull(VTax.TaxFormulaValue,0) As TaxFormulaValue, Isnull(TaxCalculateValue,0) As TaxCalculateValue, VTax.recEnable, VTax.recDirty, 0 As [Select] "
                strSql &= " From CommisionNoteTaxCalculation VTax "
                strSql &= " Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID "
                strSql &= " Where "
                strSql &= " Gen.GenID='115' And VTax.recEnable=1 "
                strSql &= " And Isnull(VTax.InvoiceHdrID,'')='" & pRowID & "' "

                strSql &= " Union "

                strSql &= " Select '' As Row_ID, '' As InvoiceHdrID, pGenRowId As TaxHeadID, Isnull(MainDescr,'') As TaxHeadName, Gen.numVal4 As SeqNo, '' As TaxFormulaType,0 As TaxFormulaValue,0 As"
                strSql &= " TaxCalculateValue,'' recEnable,'' recDirty, 0 As [Select] "
                strSql &= " From GenMst Gen "
                strSql &= " Where Gen.GenID='115' And numval3>0"
                strSql &= "     And gen.pgenrowid NOT IN ("
                strSql &= "         Select distinct VTax.TaxHeadID from CommisionNoteTaxCalculation VTax  Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID    Where  Gen.GenID='115' And "
                strSql &= "         VTax.recEnable=1  And Isnull(VTax.InvoiceHdrID,'')='" & pRowID & "'"
                strSql &= " )"
            End If

            DS = CommonFxn.GetData(strSql)
            If IsNothing(DS) Then Return False
            dt_TaxCalculation = DS.Tables(0)
            Return True
        End Function
        Private Function Save_TaxCalculation(ByVal sInvoiceHdrID As String) As Boolean
            Dim i, IsSelected As Integer
            Dim strQry, str_RowID, str_RowType, str_TaxRowID As String

            For i = 0 To dt_TaxCalculation.Rows.Count - 1
                str_RowID = Trim(dt_TaxCalculation.Rows(i).Item("Row_ID"))
                IsSelected = Val(dt_TaxCalculation.Rows(i).Item("recEnable"))
                If str_RowID.Length > 3 Then
                    str_RowType = str_RowID.Substring(0, 3)
                Else
                    str_RowType = "N_W"
                End If

                If str_RowType = "N_W" Then
                    If IsSelected < 1 Then Continue For
                    str_TaxRowID = CommonFxn.GenerateNewID("CommisionNoteTaxCalculation")
                    strQry = "Insert into CommisionNoteTaxCalculation (pRowID, LocID, InvoiceHdrID,TaxHeadID, SeqNo,TaxFormulaType,TaxFormulaValue,TaxCalculateValue, " & _
                       " recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                       " Values( '" & str_TaxRowID & "', " & _
                       " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                       " '" & sInvoiceHdrID & "'," & _
                       " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadID")) & "'," & _
                       " " & Val(dt_TaxCalculation.Rows(i).Item("SeqNo")) & ", " & _
                       " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaType")) & "', " & _
                       " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaValue")) & "', " & _
                        " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxCalculateValue")) & "', " & _
                       " 1, 1, getDate()," & _
                       " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Tax Calculation Head!")
                        Return False
                    End If
                Else
                    str_TaxRowID = Trim(dt_TaxCalculation.Rows(i).Item("Row_ID"))
                    If IsSelected = 1 Then

                        If dt_TaxCalculation.Rows(i).Item("recDirty") < 1 Then Continue For

                        strQry = "Update CommisionNoteTaxCalculation Set " & _
                            " SeqNo = " & dt_TaxCalculation.Rows(i).Item("SeqNo") & ", " & _
                            " TaxFormulaType = " & dt_TaxCalculation.Rows(i).Item("TaxFormulaType") & ", " & _
                            " TaxFormulaValue = " & dt_TaxCalculation.Rows(i).Item("TaxFormulaValue") & ", " & _
                            " TaxCalculateValue = " & dt_TaxCalculation.Rows(i).Item("TaxCalculateValue") & ", " & _
                            " recEnable=1, recDirty=1,recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(InvoiceHdrID,'') = '" & sInvoiceHdrID & "'" & _
                            " And pRowID ='" & Trim(str_TaxRowID) & "' "


                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Tax Calculation Head!")
                            Return False
                        End If

                    Else
                        strQry = "Delete From CommisionNoteTaxCalculation  Where Isnull(InvoiceHdrID,'') = '" & sInvoiceHdrID & "' And pRowID ='" & Trim(str_TaxRowID) & "'  "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete Tax Calculation Head!")
                            Return False
                        End If

                    End If


                End If

            Next
            Return True
        End Function
#End Region

        Private Function GetDebitHeader() As Boolean
            Dim blnDirty As Boolean

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DNDt", Trim(Request("txtDNDt")), blnDirty, "D")
            If blnDirty Or Trim(dtHdr.Rows(0).Item("FinYearID")) = "" Then
                dtHdr.Rows(0).Item("FinYearID") = CommonFxn.GetFiscalYear(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt"), intDtFormat)).Item("FiscalYearID")
                blnDirty = True
            End If
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DNNo", Trim(Request("txtDNNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DNRefNo", Trim(Request("txtDNRefNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DNDueDt", Trim(Request("txtDNDueDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DNAmount", Val(Request("txtDNAmount")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DNRemarks", Trim(Request("txtDNRemarks")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AutoCompute", Val(Request("chkAutoCompute")), blnDirty)
            If blnCommissionSetting Then
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Penalty", Val(Request("txtPenalty")), blnDirty)
            End If
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CurrencyID", Trim(Request("hdCurrencyID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AssoContactID", Trim(cboAssoContact.SelectedValue), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AssoFinanceID", Trim(cboFinanceOfficer.SelectedValue), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AssoAddressID", Trim(cboAssoAddress.SelectedValue), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AssoShipToID", Trim(cboShipTo.SelectedValue), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BankID", Trim(cboBank.SelectedValue), blnDirty)
            If strAssoType = "01" Then
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DepartmentID", Trim(cboDepartment.SelectedValue), blnDirty)
            End If

            GetDebitHeader = blnDirty
        End Function
        Private Sub ErrorCode2Msg(ByVal str0ErrCode As String)
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Get & Save Invoice Details "
        Private Function SaveDebitDetails(ByVal strDNHdrID As String) As Boolean
            Dim i As Integer
            Dim strNewRowID, strInvIDs As String

            ' -- Save Invoice Details -------------------------------------------------
            strNewRowID = "" : strInvIDs = ""
            For i = 0 To dtInvDtl.Rows.Count - 1
                strInvIDs &= IIf(Trim(strInvIDs) = "", "", ", ") & "'" & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & "'"
                If Trim(dtInvDtl.Rows(i).Item("pRowID")) = "" Then
                    strInvIDs &= IIf(Trim(strInvIDs) = "", "", ", ") & "'" & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & "'" ' Make the changes on 16-Aug-2011 for make the Commission Include all Invoice.
                    If Val(dtInvDtl.Rows(i).Item("IsSelected")) > 0 Then    ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("DNDtl")
                        strQry = " Insert into DNDtl (pRowID, LocID, DNHdrID, InvHdrID, " & _
                            " CurrConv, CalcDNAmount, DNAmount, recAddUser, recUser) " & _
                             " Values('" & Trim(strNewRowID) & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                             " '" & Trim(strDNHdrID) & "', '" & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & "', " & _
                             " " & Val(dtInvDtl.Rows(i).Item("CurrConv")) & ", " & _
                             " " & Math.Round(Val(dtInvDtl.Rows(i).Item("CalcDNAmount")), 2) & ", " & _
                             " " & Math.Round(Val(dtInvDtl.Rows(i).Item("DNAmount")), 2) & ", " & _
                             " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' ) "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Insert Invoice " & Trim(dtInvDtl.Rows(i).Item("InvNo")) & " in Commission Note Details.")
                            Return False
                        End If
                    End If
                Else
                    If Val(dtInvDtl.Rows(i).Item("IsSelected")) > 0 Then    ' Update
                        strInvIDs &= IIf(Trim(strInvIDs) = "", "", ", ") & "'" & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & "'" ' Make the changes on 16-Aug-2011 for make the Commission Include all Invoice.
                        If Val(dtInvDtl.Rows(i).Item("recDirty")) > 0 Then
                            strQry = " Update DNDtl set " & _
                                 " CurrConv = " & Val(dtInvDtl.Rows(i).Item("CurrConv")) & ", " & _
                                 " CalcDNAmount = " & Math.Round(Val(dtInvDtl.Rows(i).Item("CalcDNAmount")), 2) & ", " & _
                                 " DNAmount = " & Math.Round(Val(dtInvDtl.Rows(i).Item("DNAmount")), 2) & ", " & _
                                 " recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                                 " Where pRowID = '" & Trim(dtInvDtl.Rows(i).Item("pRowID")) & "' " & _
                                 "          And InvHdrID = '" & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & "' " & _
                                 "          And DNHdrID = '" & Trim(strDNHdrID) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not update Invoice " & Trim(dtInvDtl.Rows(i).Item("InvNo")) & " in Commission Note Details.")
                                Return False
                            End If
                        End If
                    Else                                                    ' Remove
                        strQry = " Delete DNDtl " & _
                             " Where pRowID = '" & Trim(dtInvDtl.Rows(i).Item("pRowID")) & "' " & _
                             "          And InvHdrID = '" & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & "' " & _
                             "          And DNHdrID = '" & Trim(strDNHdrID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not remove Invoice " & Trim(dtInvDtl.Rows(i).Item("InvNo")) & " from Commission Note Details.")
                            Return False
                        End If
                    End If
                End If
            Next
            ' -------------------------------------------------------------------------

            ' -- Update Commission Date in Invoice Header -----------------------------
            If Trim(strInvIDs) <> "" Then
                strQry = " Update InvoiceHdr set " & _
                    " CommissionDt = (Select Max(DNHdr.DNDt) From DNHdr, DNDtl " & _
                    "                       Where DNDtl.DNHdrID = DNHdr.pRowID And DNHdr.Status <> 50 " & _
                    "                               And DNDtl.InvHdrID = InvoiceHdr.pRowID) " & _
                    " Where pRowID in (" & strInvIDs & ")"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Set Commission Date in the Invoice(s).")
                    Return False
                End If
            End If
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Private Function GetDebitDetails() As Boolean
            Dim arr(), arrRow() As String
            Dim intCounter As Integer
            Dim drDtl() As DataRow

            If Trim(Request("hdSaveInvDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdSaveInvDtl")), "~")

            If IsNothing(arrRow) Then Return False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "|")
                If arr.Length < 6 Then ReDim Preserve arr(5)
                drDtl = dtInvDtl.Select("InvHdrID='" & Trim(arr(1)) & "' ")

                If drDtl.Length > 0 Then
                    If drDtl(0).Item("CurrConv") <> Val(arr(2)) _
                            Or drDtl(0).Item("CalcDNAmount") <> Val(arr(3)) _
                            Or drDtl(0).Item("DNAmount") <> Val(arr(4)) _
                            Or drDtl(0).Item("IsSelected") <> Val(arr(5)) Then

                        drDtl(0).Item("CurrConv") = Val(arr(2))
                        drDtl(0).Item("CalcDNAmount") = Val(arr(3))
                        drDtl(0).Item("DNAmount") = Val(arr(4))
                        drDtl(0).Item("IsSelected") = Val(arr(5))

                        drDtl(0).Item("recDirty") = 1
                        GetDebitDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Get & Save PO Item Commission %age "
        Private Function SavePOItemCommissionPage() As Boolean
            Dim iLoop As Integer
            Dim strInvoiceIDString, arrPOItemHdrID(), arrPOInvoiceHeaderID(), arrPOCommissionPage(), arrPOOldCommissionPage() As String

            arrPOItemHdrID = Request.Form.GetValues("hdPOItemHeaderID")
            arrPOInvoiceHeaderID = Request.Form.GetValues("hdPOInvoiceHeaderID")
            arrPOCommissionPage = Request.Form.GetValues("txtPOCommissionPage")
            arrPOOldCommissionPage = Request.Form.GetValues("hdPOCommissionPage")

            If IsNothing(arrPOItemHdrID) Or IsNothing(arrPOInvoiceHeaderID) Or IsNothing(arrPOCommissionPage) Or IsNothing(arrPOOldCommissionPage) Then Return True
            If arrPOInvoiceHeaderID.Length < arrPOItemHdrID.Length Then ReDim Preserve arrPOInvoiceHeaderID(arrPOItemHdrID.Length - 1)
            If arrPOCommissionPage.Length < arrPOItemHdrID.Length Then ReDim Preserve arrPOCommissionPage(arrPOItemHdrID.Length - 1)
            If arrPOOldCommissionPage.Length < arrPOItemHdrID.Length Then ReDim Preserve arrPOOldCommissionPage(arrPOItemHdrID.Length - 1)

            strInvoiceIDString = ""
            For iLoop = 0 To arrPOItemHdrID.Length - 1
                If Val(arrPOCommissionPage(iLoop)) <> Val(arrPOOldCommissionPage(iLoop)) Then
                    strQry = "Update POItemHdr Set " & IIf(Val(strAssoType) = 2, "CommissionVendorPage", "CommissionCustomerPage") & " = " & Val(arrPOCommissionPage(iLoop)) & " " & _
                        " Where pRowID = '" & Trim(arrPOItemHdrID(iLoop)) & "' "
                    If CommonFxn.ExecuteQuery(strQry) >= 0 Then
                        If InStr(strInvoiceIDString, "'" & arrPOInvoiceHeaderID(iLoop) & "'") < 1 Then
                            strInvoiceIDString &= IIf(Trim(strInvoiceIDString) = "", "", ",") & "'" & arrPOInvoiceHeaderID(iLoop) & "'"
                        End If
                    End If
                End If
            Next

            If Trim(strInvoiceIDString) <> "" Then
                strQry = " Update DNDtl SET " & _
                    " 	CalcDNAmount = dn.CommissionAmount * (Case When ISNULL(dbDtl.CurrConv,1) > 0 Then ISNULL(dbDtl.CurrConv,1) Else 1 End), " & _
                    " 	DNAmount = dn.CommissionAmount * (Case When ISNULL(dbDtl.CurrConv,1) > 0 Then ISNULL(dbDtl.CurrConv,1) Else 1 End) " & _
                    " From DNDtl dbDtl " & _
                    " Inner Join DNHdr dbHdr on dbHdr.pRowID = dbDtl.DNHdrID " & _
                    " Inner Join DNInvoiceDtl dn on dn.AssociateTypeID = dbHdr.AssociateTypeID And dn.AssoID = dbHdr.AssoID And dn.InvHdrID = dbDtl.InvHdrID " & _
                    " Where dbDtl.InvHdrID in (" & Trim(strInvoiceIDString) & ") And Convert(int,dbHdr.AssociateTypeID) = " & Val(strAssoType) & " "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

                strQry = " Update DNHdr SET " & _
                    " 	DNAmount = ISNULL((Select SUM(DNAmount) From DNDtl Where DNDtl.DNHdrID = DNHdr.pRowID),DNAmount) " & _
                    "   Where pRowID in (Select dbDtl.DNHdrID From DNDtl dbDtl " & _
                    "               Inner Join DNHdr dbHdr on dbHdr.pRowID = dbDtl.DNHdrID " & _
                    "               Inner Join DNInvoiceDtl dn on dn.AssociateTypeID = DNHdr.AssociateTypeID And dn.AssoID = DNHdr.AssoID And dn.InvHdrID = dbDtl.InvHdrID " & _
                    "               Where dbDtl.InvHdrID in (" & Trim(strInvoiceIDString) & ") And Convert(int,dbHdr.AssociateTypeID) = " & Val(strAssoType) & " " & _
                    "               ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If

            Return True
        End Function
#End Region
#End Region

#Region " Update Status "
        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnCancel.ServerClick, btnHold.ServerClick, btnRework.ServerClick
            Dim strErrMsg As String
            strErrMsg = POFxn.SaveDebitNoteStatus(strpRowID, IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNCLOSE", "65", IIf(UCase(sender.id) = "BTNHOLD", "20", "00"))))
            If Trim(strErrMsg) <> "" Then
                ErrorCode2Msg(strErrMsg)
                Exit Sub
            End If

            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadDataTables()
            blnRefresh = True
        End Sub
#End Region

#Region " Delete Commission Note "
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strTemp As String
            strTemp = POFxn.RemoveDebitNote(strpRowID)
            ErrorCode2Msg(strTemp)
            intCloseMe = IIf(Trim(strTemp) <> "", 0, 1)
            blnRefresh = intCloseMe = 1
        End Sub
#End Region

#Region " Break Commission Note "
        Private Sub btnBreak_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnBreak.ServerClick
            Dim dsResult As DataSet
            dsResult = CommonFxn.GetData("Exec " & IIf(dtHdr.Rows(0)("AssociateTypeID") = "01" AndAlso dtHdr.Rows(0)("AssoID") = "DEL0000158", "BreakCommissionNote", "BreakCommissionNoteDivisionWise") & " @pRowID = '" & Trim(strpRowID) & "'")
            If IsNothing(dsResult) Then
                Dim arr = Split(Trim(CommonFxn.ErrObj.ErrorMessage), "|")
                If arr.Length > 2 Then
                    ErrorCode2Msg(arr(1))
                Else
                    ErrorCode2Msg(Trim(CommonFxn.ErrObj.ErrorMessage))
                End If
            ElseIf dsResult.Tables(0).Rows.Count > 0 Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JS", "alert('" & Replace(dsResult.Tables(0).Rows(0).Item(0), ",", "\n") & "');", True)
                blnRefresh = True
                If dsResult.Tables(0).Columns.Count > 1 Then    'Successfully Generated
                    LoadDataTables()
                    'blnRefreshMe = True
                End If
            End If
        End Sub
#End Region

#Region " Upload File "
        Protected Sub btnUpload_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpload.ServerClick
            Dim strQry, strNewID, strFile, strFileName, strFileExtn, xtr() As String
            Dim dblFileSize As Double
            Dim dtCreation, dtModified As Date
            Dim dtExcel As DataTable
            ' -- Get File Details ------------------------------------------------
            strFile = inpfileup.PostedFile.FileName
            strProfileFileExtn = "xls"
            strProfileFileType = "Excel"
            dtCreation = IO.File.GetCreationTime(strFile)
            If IO.File.GetCreationTime(strFile) < "1-1-1900" Then
                dtCreation = Now.Date()
            Else
                dtCreation = IO.File.GetCreationTime(strFile)
            End If

            If IO.File.GetLastWriteTime(strFile) < "1-1-1900" Then
                dtModified = Now.Date()
            Else
                dtModified = IO.File.GetLastWriteTime(strFile)
            End If

            dblFileSize = inpfileup.PostedFile.ContentLength / 1024

            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then
                ErrorCode2Msg("Please specify the file to upload!")
                Exit Sub
            End If

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            If InStr("__" & Trim(LCase(strProfileFileExtn)) & "__" & Trim(LCase(strProfileFileExtn)) & "x__", "_" & Trim(LCase(strFileExtn)) & "_") < 1 Then ' Trim(LCase(strFileExtn)) <> Trim(LCase(strProfileFileExtn)) Then
                ErrorCode2Msg("Please specify " & strProfileFileType & " file having '" & strProfileFileExtn & "' extension.")
                Exit Sub
            End If
            ' --------------------------------------------------------------------
            If hdnlogFile.Value <> "" Then
                ' -- Server-side Validation ------------------------------------------
                strQry = "  Select DNFile.pRowID, Isnull(DNFile.FileName,'') FileName, isnull(DNFile.FileExtn,'') FileExtn, " & _
                    " Isnull(DNFile.FileCreationDate,'') FileCreationDate, isnull(DNFile.FileSize,''), " & _
                    " Isnull(DNFile.ImportDt,'') ImportDt from DebitNoteFileLog DNFile " & _
                    " Where DNFile.FileName = '" & Trim(Replace(Trim(strFileName), "'", "''")) & "' and DNFile.Processed=1  "
                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg(" File had already been uploaded ")

                    Exit Sub
                End If
            Else
                ' -- Server-side Validation ------------------------------------------
                strQry = "  Select DNFile.pRowID, Isnull(DNFile.FileName,'') FileName, isnull(DNFile.FileExtn,'') FileExtn, " & _
                    " Isnull(DNFile.FileCreationDate,'') FileCreationDate, isnull(DNFile.FileSize,''), " & _
                    " Isnull(DNFile.ImportDt,'') ImportDt from DebitNoteFileLog DNFile " & _
                    " Where DNFile.FileName = '" & Trim(Replace(Trim(strFileName), "'", "''")) & "' and Processed=1 "
                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg(" File had already been uploaded ")
                    Exit Sub
                End If
            End If

            ' --------------------------------------------------------

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Insert EDI Import File Log")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            If Val(cboUploadFlag.SelectedValue) > 0 Then

                ' -- Save File Log ---------------------------------------------------
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If
                strNewID = CommonFxn.GenerateNewID("DebitNoteFileLog")

                strQry = " INSERT INTO DebitNoteFileLog (pRowID,LocID,FileName ,FileExtn,FileSize ,FileCreationDate,ImportDt,recDirty, " & _
                    "recEnable ,recUser,recDt) " & _
                    " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    "  '" & Trim(Replace(Trim(strFileName), "'", "''")) & "', " & _
                    " '" & Trim(Replace(Trim(strFileExtn), "'", "''")) & "', " & dblFileSize & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtCreation, intDtFormat), intDtFormat) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtModified, intDtFormat), intDtFormat) & ", " & _
                    "  1, 1, '" & CommonFxn.User.ID & "', getdate() ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Update File Log")
                    Exit Sub
                End If
                strHdrFileLogID = strNewID
                hdnFileLogID.Value = strNewID
                ' --------------------------------------------------------------------

                ' -- Upload File to Server -------------------------------------------
                strFileName = strNewID & "." & strFileExtn
                strLogFileName = strFileName
                hdnlogFile.Value = strLogFileName
                strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "CommissionNote\" & Trim(strFileName)
                Try
                    System.IO.File.Delete(strFile)
                    inpfileup.PostedFile.SaveAs(strFile)

                Catch ex As Exception
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg(ex.Message)
                    Exit Sub
                End Try
                ' --------------------------------------------------------------------

                CommonFxn.ExecuteQuery("COMMIT TRAN")
                ErrorCode2Msg("")
            Else
                strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "CommissionNote\DnTempLog.xlsx"
                Try
                    System.IO.File.Delete(strFile)
                    inpfileup.PostedFile.SaveAs(strFile)
                    strFileName = "DnTempLog.xlsx"
                Catch ex As Exception

                    Exit Sub
                End Try
            End If
            ' -- Import Data ----------------------------------------------------
            dtExcel = ReadExcelFile(strFile, strProfileFileExtn, strFileName)
            Dim intClm As Integer


            If dtExcel Is Nothing Then
                System.IO.File.Delete(strFile)
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If
                strQry = "Delete From DebitNoteFileLog where pRowID='" & strNewID & "'"
                CommonFxn.ExecuteQuery(strQry)
                CommonFxn.ExecuteQuery("COMMIT TRAN")
            Else
                If Trim(dtExcel.Columns(0).ColumnName) <> "InvoiceNo" Then
                    ErrorCode2Msg("Invalid File Format")
                    Exit Sub
                End If
                If Trim(dtExcel.Columns(1).ColumnName) <> "PONO" Then
                    ErrorCode2Msg("Invalid File Format")
                    Exit Sub
                End If
                If Trim(dtExcel.Columns(2).ColumnName) <> "DC" Then
                    ErrorCode2Msg("Invalid File Format")
                    Exit Sub
                End If
                If Trim(dtExcel.Columns(3).ColumnName) <> "VendorName" Then
                    ErrorCode2Msg("Invalid File Format")
                    Exit Sub
                End If
                If Trim(dtExcel.Columns(4).ColumnName) <> "USD" Then
                    ErrorCode2Msg("Invalid File Format")
                    Exit Sub
                End If
                SaveInTemp(dtExcel, strNewID)

            End If
            ' --------------------------------------------------------------------
            ' -- Refresh Data ----------------------------------------------------
            LoadDataTables()
            ' --------------------------------------------------------------------

        End Sub
        Public Function ReadExcelFile(ByVal strFilePath As String, ByVal strFileExt As String, ByRef strFileName As String) As DataTable
            Dim dtExlObj As DataTable
            If Trim(strFileName) = "" Then Exit Function

            Dim ExlObj As New ExcelObject(strFilePath)
            Try
                dtExlObj = ExlObj.GetSchema()
                Dim int As Int16 = dtExlObj.Rows.Count
                For Each DrExl As DataRow In dtExlObj.Rows
                    ReadExcelFile = ExlObj.ReadTable(Trim(DrExl("TABLE_NAME")))
                    If IsNothing(ReadExcelFile) OrElse ReadExcelFile.Rows.Count < 1 Then Continue For
                    Exit For
                Next
                ExlObj.CloseConnection()
                dtExlObj = Nothing : ExlObj = Nothing
            Catch
                ErrorCode2Msg("Could not Update File Log")
                ExlObj.CloseConnection()
            End Try
            Return ReadExcelFile
        End Function
        Public Sub SaveInTemp(ByVal dtExcelData As DataTable, Optional ByVal strLogHdrId As String = "", Optional ByVal isOnlyLog As Boolean = False)
            Dim ErrorMsg, ErrorMsg0, ErrorMsg1, strtemplog As String
            Dim LogErrorRow() As Data.DataRow
            Dim dtAllPendingInv As DataTable
            Dim intLoop, intDistict, inttrimloop As Integer
            Dim dblUSD As Double
            For inttrimloop = 0 To dtExcelData.Rows.Count - 1
                If Not IsDBNull(dtExcelData.Rows(inttrimloop).Item("InvoiceNo")) Then
                    dtExcelData.Rows(inttrimloop).Item("InvoiceNo") = Trim(Replace(dtExcelData.Rows(inttrimloop).Item("InvoiceNo").ToString.Trim, " ", ""))
                Else
                    dtExcelData.Rows(inttrimloop).Item("InvoiceNo") = ""
                End If
            Next
            Dim dtLog As New DataTable
            Dim view As DataView = New DataView(dtExcelData)
            Dim dtdistinctDtl As DataTable = dtExcelData.DefaultView.ToTable(True, "InvoiceNo")
            dtdistinctDtl.Columns.Add("USD", GetType(Double))
            dtdistinctDtl.Columns.Add("ErrorMsg", GetType(String))
            For intDistict = 0 To dtdistinctDtl.Rows.Count - 1
                'If Not IsDBNull(dtdistinctDtl.Rows(intDistict).Item("InvoiceNo")) Then
                If Not IsDBNull(dtdistinctDtl.Rows(intDistict).Item("InvoiceNo")) Then
                    If Trim(dtdistinctDtl.Rows(intDistict).Item("InvoiceNo")) <> "" Then
                        Dim condition = "InvoiceNo='" & dtdistinctDtl.Rows(intDistict).Item("InvoiceNo") & "'"
                        Try
                            dblUSD = dtExcelData.Compute("SUM(USD)", condition)
                        Catch ex As Exception
                            ErrorCode2Msg("Invalid File Format")
                            hdnlogFile.Value = ""
                            Exit Sub
                        End Try

                        dtdistinctDtl.Rows(intDistict).Item("USD") = dblUSD
                    End If
                End If
            Next
            dtLog.Columns.Add("InvoiceNo", GetType(String))
            dtLog.Columns.Add("USD", GetType(Double))
            dtLog.Columns.Add("ErrorMsg", GetType(String))

            strQry = "  Select tbl.InvAmount, Round(CONVERT(money, tbl.CommissionAmount),2) CommissionAmount,  Replace(lTrim(rTrim(iHdr.InvNo)),' ','') InvNo From ( Select dn.InvHdrID, dn.AssoID2, dn.InvAmount, " & _
                  " dn.CommissionAmount From DNInvoiceDtl dn Where dn.AssociateTypeID ='01' AND dn.ExcludeFromDebitNote < 1 And " & _
                  " dn.AssociateTypeID +'|'+ dn.AssoID +'|'+ dn.InvHdrID +'|'+ dn.CompanyID not in   ( Select AnyDNH.AssociateTypeID +'|'+ " & _
                  " AnyDNH.AssoID +'|'+ AnyDND.InvHdrID + '|'+AnyDNH.CompanyID From DNDtl AnyDND Inner Join DNHdr AnyDNH on AnyDNH.pRowID =  " & _
                  " AnyDND.DNHdrID And AnyDNH.Status <> 50  Where AnyDNH.AssociateTypeID = dn.AssociateTypeID And AnyDNH.AssoID = dn.AssoID " & _
                  " And AnyDND.InvHdrID = dn.InvHdrID  ) ) tbl Inner Join InvoiceHdr iHdr on iHdr.pRowID = tbl.InvHdrID  " & _
                  " Inner Join AssoHeader a on a.pRowID = tbl.AssoID2 Left Join VesselAwbDtl vAWB on vAWB.pRowID = iHdr.AWBNo   " & _
                  " Left Join VesselHeader VH on VH.pRowID = vAWB.VesselHdrID   Where Convert(int, iHdr.Status) = 20  And  " & _
                  " Isnull(VH.ActETD,'')<>''    Order by  iHdr.InvDt Asc, iHdr.InvNo  "
            'and Replace(lTrim(rTrim(iHdr.InvNo)),' ','')='" & Trim(Replace(dtdistinctDtl.Rows(intLoop).Item("InvoiceNo").ToString.Trim, " ", "")) & "'
            DataSet = CommonFxn.GetData(strQry)
            dtAllPendingInv = DataSet.Tables(0)

            For intLoop = 0 To dtdistinctDtl.Rows.Count - 1

                If Not IsDBNull(dtdistinctDtl.Rows(intLoop).Item("InvoiceNo")) Then
                    If Trim(dtdistinctDtl.Rows(intLoop).Item("InvoiceNo")) <> "" And dtAllPendingInv.Rows.Count > 0 Then
                        ErrorMsg = "" : ErrorMsg0 = "" : ErrorMsg1 = ""
                        Dim gvInvoice As DataView = New DataView(dtAllPendingInv)
                        gvInvoice.RowFilter = "InvNo='" & Trim(Replace(dtdistinctDtl.Rows(intLoop).Item("InvoiceNo").ToString.Trim, " ", "")) & "'"
                        If gvInvoice.Count > 0 Then
                            Dim gvAmout As DataView = New DataView(dtAllPendingInv)
                            gvAmout.RowFilter = "InvNo='" & Trim(Replace(dtdistinctDtl.Rows(intLoop).Item("InvoiceNo").ToString.Trim, " ", "")) & "' and CommissionAmount='" & Math.Round(CDbl(Trim(dtdistinctDtl.Rows(intLoop).Item("USD"))), 2, MidpointRounding.ToEven) & "'"
                            If gvAmout.Count < 1 Then
                                ErrorMsg1 = "Commission Amount"
                            End If
                        Else
                            ErrorMsg0 = "Invoice No."
                        End If
                        If ErrorMsg0 <> "" AndAlso ErrorMsg1 <> "" Then ErrorMsg = ErrorMsg0 & " And " & ErrorMsg1 & "Not Found"
                        If ErrorMsg0 <> "" And ErrorMsg1 = "" Then ErrorMsg = ErrorMsg0 & " not found."
                        If ErrorMsg0 = "" And ErrorMsg1 <> "" Then ErrorMsg = " Invoice Commission Amount mis-match"
                        If ErrorMsg0 = "" And ErrorMsg1 = "" Then ErrorMsg = "OK"
                        dtLog.Rows.Add(dtdistinctDtl.Rows(intLoop).Item("InvoiceNo"), dtdistinctDtl.Rows(intLoop).Item("USD"), ErrorMsg)
                    End If
                End If
            Next
            Dim i As Integer = 0
            If Val(cboUploadFlag.SelectedValue) > 0 Then
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If
                For i = 0 To dtLog.Rows.Count - 1
                    If Not IsDBNull(dtdistinctDtl.Rows(i).Item("InvoiceNo")) Then
                        If Trim(dtLog.Rows(i).Item("InvoiceNo")) <> "" Then
                            Dim NewLogID As String = CommonFxn.GenerateNewID("DebitNoteFileLogDtl")
                            strQry = "INSERT INTO DebitNoteFileLogDtl(pRowID,LocID,FileName ,LogHdrID,InvoiceNo,PoNO,DC,VendorName ,Amount, " & _
                                " ErrorMsg ,recDirty,recEnable,recUser ,recDt) " & _
                                " Values ('" & NewLogID & "','" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                                " '" & strLogFileName & "','" & strLogHdrId & "','" & dtLog.Rows(i).Item("InvoiceNo") & "', " & _
                                "Null,Null, " & _
                                " Null," & dtLog.Rows(i).Item("USD") & "," & _
                                " '" & dtLog.Rows(i).Item("ErrorMsg") & "',1,1,'" & CommonFxn.User.ID & "',getdate())"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Insert File Log")
                                Exit Sub
                            End If
                        End If
                    End If
                Next
                CommonFxn.ExecuteQuery("COMMIT TRAN")
                strtemplog = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "CommissionNote\Log\" & Trim(hdnlogFile.Value)
                blnisProcessUploded = True
            Else
                strtemplog = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\DnTempLog.xlsx"
                blntempUploded = True
            End If

            If System.IO.File.Exists(strtemplog) Then
                System.IO.File.Delete(strtemplog)
            End If
            PopulateSheet(dtLog, strtemplog)


        End Sub
        Public Sub PopulateSheet(ByVal dt As DataTable, ByVal File As String)
            Dim Window As Excel.Window
            Dim oXL As New Excel.Application '= CType(CreateObject("Excel.Application"), Excel.Application)
            Dim oWB As Excel.Workbook
            Dim oSheet As Excel.Worksheet
            Dim oRng As Excel.Range
            oXL.Visible = True
            oWB = oXL.Workbooks.Add
            oSheet = CType(oWB.ActiveSheet, Excel.Worksheet)
            Dim dc As DataColumn
            Dim dr As DataRow
            Dim colIndex As Integer = 0
            Dim rowIndex As Integer = 0
            oXL.Visible = False
            For Each dc In dt.Columns
                oXL.Visible = False
                colIndex = colIndex + 1
                oXL.Cells(1, colIndex) = dc.ColumnName
            Next
            For Each dr In dt.Rows
                oXL.Visible = False
                rowIndex = rowIndex + 1
                colIndex = 0
                For Each dc In dt.Columns
                    oXL.Visible = False
                    colIndex = colIndex + 1
                    oXL.Cells(rowIndex + 1, colIndex) = dr(dc.ColumnName)
                Next
            Next
            oSheet.Cells.Select()
            oSheet.Columns.AutoFit()
            oSheet.Rows.AutoFit()
            oXL.Visible = False
            oXL.UserControl = False
            oWB.SaveAs(File)
            oRng = Nothing
            oXL.Quit()
            ExcelCleanUp(oXL, oWB, oSheet)
        End Sub
        Private Sub ExcelCleanUp(ByVal oXL As Excel.Application, ByVal oWB As Excel.Workbook, ByVal oSheet As Excel.Worksheet)
            GC.Collect()
            GC.WaitForPendingFinalizers()
            System.Runtime.InteropServices.Marshal.FinalReleaseComObject(oXL)
            System.Runtime.InteropServices.Marshal.FinalReleaseComObject(oSheet)
            System.Runtime.InteropServices.Marshal.FinalReleaseComObject(oWB)
            oSheet = Nothing
            oWB = Nothing
            oXL = Nothing
        End Sub
#End Region

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.DebitNoteEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("DebitNoteTaxCalculation", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/DebitNote/Scripts/DebitNoteTaxCalculation.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('DEBITNOTEENTRY', DebitNoteEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------
            sbScript.Append(" function ViewFile(jFileName){ " + vbNewLine)
            sbScript.Append("     window.open(jFileName); } " + vbNewLine)
            '---------------------------------------------------------------------
            sbScript.Append(" var jCommissionTotal = " & dblTotalCommission & "; " & vbNewLine)
            sbScript.Append(" var jCommissionComputed = " & dblTotalComputed & "; " & vbNewLine)
            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            If TaxStatus = True Then
                Dim scrpt1 As String = BuildClientSideScript_TaxCalcultion()
                sbScript.Append(scrpt1 & " " & vbNewLine)
            End If

            If blnCommissionSetting AndAlso blnShowBusinessCompletionPercentage AndAlso IsPostBack Then
                If Trim(dt_BusinessPercentage.Rows(0)(0)) <> "" Then
                    sbScript.Append("alert('" & FrontObject.FixJSText(Replace(dt_BusinessPercentage.Rows(0)(0), "\n", vbCrLf)) & "'); " & vbNewLine)
                End If
            End If

            sbScript.Append("function CalculateAmount() { " & vbNewLine)
            sbScript.Append("var amt = 0; " & vbNewLine)
            sbScript.Append("var i, str = 0, Amount= 0; " & vbNewLine)
            sbScript.Append("for (i = 0; i < " & dtInvDtl.Rows.Count & " ; i++) { " & vbNewLine)
            sbScript.Append("   amt = getNumeric(GetValueByID('txtDtlDNAmount_' + i)); " & vbNewLine)
            ' strSomeScript &= "   alert(amt); " & vbNewLine
            sbScript.Append("   Amount = Amount + getNumeric(amt); " & vbNewLine)
            'strSomeScript &= "   alert(Amount); " & vbNewLine
            sbScript.Append("} " & vbNewLine)

            sbScript.Append("  var TblObj = GetObjectByID('TBL_" + strTaxesCalculation + "'" + ");" & vbNewLine)
            sbScript.Append(" TotalAmt = getNumeric(GetValueByID('txtDtlTotalDNAmount'));" & vbNewLine)
            sbScript.Append("    if (TblObj == null) { " & vbNewLine)
            sbScript.Append("  SetValueByID('txtTotalCost', '', roundfloat(TotalAmt, 2));" & vbNewLine)
            sbScript.Append("  SetValueByID('txtValueTotalAmount', '', roundfloat(TotalAmt, 2));" & vbNewLine)
            sbScript.Append("  SetValueByID('txtDNAmount', '', roundfloat(TotalAmt, 2));" & vbNewLine)
            sbScript.Append("  return true; " & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append(" else " & vbNewLine)
            sbScript.Append(" { " & vbNewLine)
            sbScript.Append("   SetValueByID('txtTotalCost', '', getNumeric(Amount.toFixed(2))); " & vbNewLine)
            sbScript.Append("   if(getNumeric(GetValueByID('txtVPOTotalTax')) < 1 && getNumeric(GetValueByID('txtValueTotalAmount')) < 1)" & vbNewLine)
            sbScript.Append("       SetValueByID('txtValueTotalAmount','',getNumeric(Amount.toFixed(2)))" & vbNewLine)
            sbScript.Append("   return true; " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            sbScript.Append("CalculateAmount();" & vbNewLine)
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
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
#Region " Tab View Config "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Sub SaveTabConfig(ByVal strFormID As String, ByVal intNewSetting As Int16)
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveTabConfig(strFormID, intNewSetting)
        End Sub
#End Region

        'Protected Sub cboMasterBL_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboMasterBL.SelectedIndexChanged
        '    FrontObject.FillDropDown(cboContainer, "--Not Selected--~0|" & strContainerList)
        'End Sub
    End Class
End Namespace