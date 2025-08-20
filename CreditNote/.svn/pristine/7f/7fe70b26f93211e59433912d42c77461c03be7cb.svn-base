Imports C1.Web.UI.Controls.C1Menu
Imports System.Data.OleDb
Imports System.Collections.Generic

Namespace BuyerEaseBH

    Partial Class CreditNoteEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public PDFFxn As PDFReportFunction
        Public dtHdr, dtInvDtl, dtFormConfig, dtTaxCalculation As DataTable
        Public DataSet As DataSet
        Public Ndr As DataRow
        Public blntempUploded As Boolean = False
        Public blnisProcessUploded As Boolean = False
        Public strOptionID, strCurrConValue, strInvHdrID, strRemoveStatus, strCompanyID, strDNNoCaption, strProfileFileExtn, strProfileFileType, strLogFileName, strHdrFileLogID As String
        Public strParamString, strQry, strAuditLog, strSearchPageForString As String
        Public intDtFormat, intMode, intCloseMe, intPageSize, intSelectedPage, intTotalPages, IsReadOnly, IsStatus As Integer
        Public dblTotalCommission, dblTotalComputed As Double
        Public blnRefresh, blnShowClaim, IsPOApprovalEnabled, blnExcelUploadEnable As Boolean
        Public strpRowID, strAssoID, strAssoType As String
        Public strTaxesCalculation As String = "TaxesCalculation"

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(CreditNoteEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '------------------------------------------------------------------

            'Param List
            strOptionID = Trim(Request("OptionID"))
            strAssoType = Trim(Request("AssoType"))
            strAssoID = Trim(Request("AssoID"))
            strpRowID = Trim(Request("pRowID"))
            strCompanyID = Trim(Request("CompanyID"))
            intMode = Val(Request("Mode"))
            'Param List



            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intPageSize = Val(CommonFxn.User.UserPreferences.Item("PageSize301043"))
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            blnShowClaim = Val(CommonFxn.GetValidationValue(51)) > 0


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

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            btnSubmit.Attributes.Add("onclick", "return CallSubmitN()")

            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the Agent Commission Note?');")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the Agent Commission Note?');")
            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CANCEL the the Agent Commission Note?');")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the the Agent Commission Note?');")
            btnRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to REWORK the the Agent Commission Note?');")
            btnApprove.Attributes.Add("onclick", "return ValidationRule();")

            Me.Title = "Agent Commission Note"

            ErrorCode2Msg("")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("CREDITNOTEENTRY")
            BuildDocMenu()
            BuildClientSideScript()
        End Sub
        Private Sub BuildDocMenu()
            Dim c1MenuItem As New C1MenuItem

            C1MenuDocPrint.Items.Clear()


            ' --- Save ---------------------------------------
            If btnSubmit.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, IIf(intMode > 0, "Update", "Save"), "javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")", "..\sysImages\icon_Save.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Rework PO -----------------------------------
            If btnRework.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", "..\sysImages\undo.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Hold ---------------------------------------
            If btnHold.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Hold", "javascript:ClickServerSizeButton(" & Chr(34) & btnHold.ClientID & Chr(34) & ")", "..\sysImages\flag_red.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Approve --------------------------------------
            If btnApprove.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Approve", "javascript:ClickServerSizeButton(" & Chr(34) & btnApprove.ClientID & Chr(34) & ")", "..\sysImages\accept.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            '' --- Cancel --------------------------------------
            If btnCancel.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Cancel", "javascript:ClickServerSizeButton(" & Chr(34) & btnCancel.ClientID & Chr(34) & ")", "..\sysImages\BookClosr.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Close --------------------------------------
            If btnClose.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")", "..\sysImages\icon_book.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Delete PO -----------------------------------
            If btnDelete.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", "..\sysImages\delete.png")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            '------------------------------------------------

            '' === Print Sub Menu ================================================================
            If Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Print", "", "..\sysImages\Print.jpg")
                C1MenuDocPrint.Items.Add(c1MenuItem)

                ' --- Build Menu ---------------------------------
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101, "Debit Note", "javascript:OpenCNReport('AGENTDN_BASIC','" & strpRowID & "',0)")
                ' -----------------------------------------------
            End If
            ' ===================================================================================
            C1MenuDocPrint.Visible = C1MenuDocPrint.Items.Count > 0
            C1MenuDocPrint.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub

#Region " Load Data "
        Private Function LoadDataTables() As Boolean

            'If CommonFxn.User.ContactType > 0 Then Return False
            '======== Load Query ==========================================================================
            '-------- Load Header ---------------------------------------------
            If strpRowID <> "" And intMode > 0 Then
                strQry = " Select  CAH.pRowID,CAH.CANo, CAH.CADt, CAH.CADueDt, CAH.CASrNo, CAH.FinYearID,CAH.AssociateTypeID, CAH.AssoID,IsNull(AH.DisplayName,'') As ASSODS, CAH.CurrencyID, " & _
               " CAH.CompanyID,ISNULL(Comp.DisplayName,'') as  CompanyDS, CAH.BankID, CAH.CommissionAmount, CAH.CARemarks, CAH.Status,  " & _
               " CAH.recEnable, CAH.recDirty, CAH.recAddUser, CAH.recAddDt, CAH.recUser, CAH.recDt, CAH.TaxAmount, CAH.NetAmount,  " & _
               " ISNUll(Comp.DisplayName,'') Company,ISNUll(AH.DisplayName,'') ASSODS,'' As CancelReason,Isnull((Select Count(CANoteHDRID) from CNDTL Where CANoteHDRID=CAH.pRowID),0) As  IsRefFlag " & _
               " from CANoteHdr CAH " & _
               " Left Join AssoHeader AH on AH.pRowID=CAH.AssoID " & _
               " Left Join AssoHeader Comp on Comp.pRowID=CAH.CompanyID " & _
               " Where CAH.pRowID='" & strpRowID & "' "

            Else
                strQry = "Select Top 1 '' As pRowID,'' LocID,'' As CANo,GetDate() As CADt,GetDate() As CADueDt,0 AS CASrNo,'' As FinYearID, " & _
                    " '21' AssociateTypeID,CH.AssoID,IsNull(AH.DisplayName,'') As ASSODS,'' As CurrencyID,CH.CompanyID,ISNULL(Comp.DisplayName,'') as  CompanyDS,'' As BankID,0 As CommissionAmount,'' As CARemarks,0 As Status, " & _
                    " 1 As recEnable,0 As recDirty,0 As TaxAmount,0 As NetAmount,'' As CancelReason,GetDate() As recAddDt,0 As IsRefFlag " & _
                    " from AgentCommissionDtl CH " & _
                    " Left Join AssoHeader AH on AH.pRowID=CH.AssoID " & _
                    " Left Join AssoHeader Comp on Comp.pRowID=CH.CompanyID " & _
                    " Where CH.CompanyID='" & strCompanyID & "' And CH.AssoID='" & strAssoID & "'  "
            End If
           
          
            '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) Then Return False
            dtHdr = DataSet.Tables(0)
            If dtHdr.Rows.Count < 1 Then Return False
            strCompanyID = Trim(dtHdr.Rows(0).Item("CompanyID"))
            strAssoID = Trim(dtHdr.Rows(0).Item("AssoID"))

            strQry = "Select Isnull(ACD.InvoiceNo,'') As InvoiceNo,ACD.InvoiceDt,Isnull(ACD.InvAmount,0) As InvAmount, " & _
               "ACD.AgentCommissionAmount,ACD.CommissionDt,CND.pRowID,CND.InvHdrID,ACD.CurrencyID, " & _
               "CurrencyDescr = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
               "Isnull(CND.CurrConv,0) As CurrConv,Isnull(CND.CalcCAAmount,0) As CalcCNAmount,Isnull(CND.CAAmount,0) As CommissionAmount, " & _
               "CND.recEnable As IsSelected,Isnull((Select Sum(Isnull(CANoteDtl.CAAmount,0)/(Case When Isnull(CANoteDtl.CurrConv,0) > 0 Then CurrConv Else 1 End)) from CANoteDtl Inner Join CANOTEHDR on CANOTEHDR.pRowID=CANoteDtl.CANoteHdrID Where CANOTEHDR.Status<>50 And InvHDRID=CND.InvHdrID And CANoteHdrID<>CND.CANoteHdrID ),0) As RecdTD,(Case When Isnull(CND.CalcCAAmount,0)=IsNull(CND.CAAmount,0) Then 0 Else 1 End) As AFLAG " & _
               "from CANoteDtl CND  " & _
               "INNER JOIN AgentCommissionDtl ACD on ACD.InvHdrID=CND.InvHdrID  " & _
               "Left Join GenMst gdCurr on gdCurr.pGenRowID = ACD.CurrencyID   " & _
               "Where CND.CANoteHdrID='" & strpRowID & "' "

            strQry &= " Union "
            'Received Till Date
            'Isnull((Select Sum(Isnull(CANoteDtl.CAAmount,0)/(Case When Isnull(CANoteDtl.CurrConv,0) > 0 Then CurrConv Else 1 End))  from CANoteDtl Inner Join CANOTEHDR on CANOTEHDR.pRowID=CANoteDtl.CANoteHdrID Where CANOTEHDR.Status<>50 And InvHDRID=ACD.InvHdrID),0)
            strQry &= " Select * From ( "
            strQry &= "Select ACD.InvoiceNo,ACD.InvoiceDt,Isnull(ACD.InvAmount,0) As InvAmount, " & _
               "ACD.AgentCommissionAmount,ACD.CommissionDt,'' As pRowID,ACD.InvHdrID,ACD.CurrencyID, " & _
               "CurrencyDescr = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End),  " & _
               "0 As CurrConv,0 As CalcCNAmount,0 As CommissionAmount,0 AS IsSelected,0 As RecdTD,0 As AFLAG " & _
               "from AgentCommissionDtl ACD  " & _
               "Left Join GenMst gdCurr on gdCurr.pGenRowID = ACD.CurrencyID " & _
               " Where ACD.CompanyID='" & strCompanyID & "' And  ACD.AssoID='" & strAssoID & "' And ACD.InvHdrID Not In (Select InvHdrID from CANoteDtl Where CANoteHDRID='" & strpRowID & "' ) And ACD.InvHdrID Not In (Select InvHdrID from CANoteDtl Inner Join CANOTEHDR on CANOTEHDR.pRowID=CANoteDtl.CANoteHdrID Where CANOTEHDR.Status<>50 And InvHDRID=ACD.InvHdrID)   " & _
               " ) As T Where Isnull(T.AgentCommissionAmount,0)>0  " & _
               " " & _
               ""
            strQry &= "          " & Chr(253) & "            "
            strQry &= "Select VTax.pRowID As Row_ID,Isnull(VTax.CANoteHdr_ID,'') As CNHdr_ID,VTax.TaxHeadID,Isnull(MainDescr,'') As TaxHeadName, " & _
                " Isnull(VTax.SeqNo,0) As SeqNo,Isnull(VTax.TaxFormulaType,0) As TaxFormulaType, " & _
                " Isnull(VTax.TaxFormulaValue,0) As TaxFormulaValue,Isnull(TaxCalculateValue,0) As TaxCalculateValue,VTax.recEnable,VTax.recDirty  " & _
                " from CANoteTaxCalculation VTax " & _
                " Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID " & _
                " Where  Gen.GenID='115' And VTax.recEnable=1  " & _
                " And Isnull(VTax.CANoteHdr_ID,'')='" & strpRowID & "' "
            strQry &= " Union " & _
               " Select '' As Row_ID,'' As CNHdr_ID,Gen.pGenRowID As TaxHeadID,Isnull(MainDescr,'') As TaxHeadName, Isnull(Gen.numVal4,0) As SeqNo, " & _
               " Isnull(Gen.numVal1,0) As TaxFormulaType,Isnull(Gen.numVal2,0) As TaxFormulaValue,0 As TaxCalculateValue,0 As recEnable,0 As recDirty " & _
               " from GenMst Gen  Where Gen.GenID='115' And Gen.numVal3=1 " & _
               " And Gen.pGenRowID Not In (Select TaxHeadID from CANoteTaxCalculation Where CANoteHdr_ID='" & strpRowID & "') "

            DataSet = CommonFxn.GetData(strQry)
            dtInvDtl = DataSet.Tables(0)
            dtTaxCalculation = DataSet.Tables(1)



            '==============================================================================================
            CheckMode()
            '======== Set Form Objects ====================================================================
            If Not IsPostBack Then
                FrontObject.FillGenDef(cboCurrency, "180", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End") ' , "", "[not selected]")
                FrontObject.FindDropDown(cboCurrency, dtHdr.Rows(0).Item("CurrencyID"))
            End If
            If intMode > 0 Then cboCurrency.Enabled = IsReadOnly < 1





            Return True
        End Function
        Private Sub CheckMode()
            IsStatus = Val(dtHdr.Rows(0).Item("Status"))
            If IsStatus > 0 Then : IsReadOnly = 1 : Else : IsReadOnly = 0 : End If
            btnSubmit.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & IIf(intMode > 0, "011", "001")) 'Edit And Add
            btnSubmit.Visible = IsStatus <> 70 And IsStatus <> 65 And IsStatus <> 50 And IsStatus <> 18
            btnApprove.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") And IsStatus = 0 'Approve
            btnClose.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") And IsStatus = 70 'Close
            btnDelete.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") And IsStatus < 65 'Delete

            btnCancel.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") 'Cancel

            btnHold.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") And IsStatus = 0 'Hold

            btnRework.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") And (IsStatus = 18 Or IsStatus = 70) 'Rework
            If IsStatus = 18 Then btnHold.Visible = False : btnCancel.Visible = False : btnDelete.Visible = False : btnClose.Visible = False
            If IsStatus = 65 And IsStatus = 50 Then btnHold.Visible = False : btnRework.Visible = False : btnCancel.Visible = False : btnDelete.Visible = False : btnClose.Visible = False : btnApprove.Visible = False

            If Val(dtHdr.Rows(0).Item("IsRefFlag")) > 0 Then btnHold.Visible = False : btnRework.Visible = False : btnCancel.Visible = False : btnDelete.Visible = False : btnSubmit.Visible = False

        End Sub
#End Region

#Region " Display Data "
        Public Sub DisplayCNDetailPart()
            If IsNothing(dtInvDtl) Then Exit Sub
            Dim strAnchorString As String
            Dim intChkAllPayment As Integer = 0
            Dim dr() As DataRow
            dr = dtInvDtl.Select("pRowID<>''")
            If dr.Length > 0 Then
                intChkAllPayment = 0
                intChkAllPayment = dtInvDtl.Compute("Sum(AFLAG)", "prowID<>''")
            End If
            Dim intShowNoShow As FrontCommon.FormContentShow
            intShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "CNInvDtl")
            Dim AmtInRcptCurrancy, AmtInInvCurrancy, AmtTotalBalanceToRecieve As Double
            '======== Column Heading ======================================================================
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='9' class='BorderLeftSilver BorderTopSilver BorderBottomWhite'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
           " onclick='ShowTree(" & Chr(34) & "CNInvDtl" & Chr(34) & ", true)' " & _
           " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                   & "/sysImages/" & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
           " name='exImg" & "CNInvDtl" & "' id='exImg" & "CNInvDtl" & "' />")



            Response.Write("&nbsp;<a id='InvoiceDetail' name='InvoiceDetail' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "CNInvDtl" & Chr(34) & ", true)' style='Font-Weight:" & IIf(intShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";'>")
            Response.Write("Invoice Details</a>")


            Response.Write("</td>")
            Response.Write("<td  align='Left' class='BorderTopSilver  BorderRightSilver BorderBottomWhite'>")
            Response.Write("</td>")
            Response.Write("</tr>")

            'Header Row
            '-------- Row 1 ---------------------------------------------------
            Response.Write("<tr height='18' id='ex" & "CNInvDtl" & "' name='ex" & "CNInvDtl" & "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td align='center' width='48%' colspan='5' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderBottomWhite Bold XXSmall'>Invoice Details</td>")

            Response.Write("<td align='center' width='30%' colspan='6' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>Commission Details</td>")
            Response.Write("</tr>")
            '------------------------------------------------------------------

            '-------- Row 2 ---------------------------------------------------
            Response.Write("<tr height='18' id='ex" & "CNInvDtl" & "' name='ex" & "CNInvDtl" & "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")
            Response.Write("<td align='center' width='1%' align='center' valign='middle' class='silver BorderLeftSilver BorderBottomSilver Bold XXSmall'>")
            Response.Write("<input type=checkbox id='chkAllInvoice' name='chkAllInvoice' value='1' onclick=javascript:ChkAllList(this) " & IIf(IsReadOnly > 0, " disabled ", "") & " />")
            Response.Write("</td>")
            Response.Write("<td align='center' colspan='1' width='9%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~71~71")) & "&nbsp;</td>")
            Response.Write("<td align='center' width='4%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Date</td>")
            Response.Write("<td align='center' colspan='2' width='10%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Invoice Amount</td>")
            Response.Write("<td align='center' colspan='2' width='10%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Commission Amount</td>")
            'Response.Write("<td align='center' colspan='2' width='6%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Received-T-D</td>")

            Response.Write("<td width='1%' align='center' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>")
            Response.Write("<a class='AncHomePage XXSmall' " & IIf(IsReadOnly < 1, "href='javascript:FeedCurrencyConversion()'", "") & " >Conv. Rate to <span id='ancCurrCaption'>" & Trim(cboCurrency.SelectedItem.Text) & "</span></a>")
            If IsReadOnly < 1 Then Response.Write("&nbsp;<img style='CURSOR: pointer' alt='Enter Currency Conversion' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif' onclick='javascript:FeedCurrencyConversion()' />")
            Response.Write("</td>")


            'Response.Write("<td align='center' width='4%'  valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>")
            'Response.Write("<a class='questext XXSmall' id='ancConvRate' " & IIf(intMode < 1, "href='javascript:FeedCurrencyConversion()'", "") & " >")
            'Response.Write("Conv. To " & Trim(cboCurrency.SelectedItem.Text) & "</a>")
            'Response.Write("&nbsp;<img style='cursor: pointer' alt='Enter Currency Conversion' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif' onclick='javascript:FeedCurrencyConversion()' />")
            'Response.Write("</td>")
            Response.Write("<td align='center' colspan='1' width='6%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Computed</td>")
            Response.Write("<td align='center' width='6%' valign='middle' class='silver BorderBottomSilver Bold XXSmall BorderRightSilver'>Commission<br>")
            Response.Write("<input type=checkbox id='chkAdjuctTotalAmt' name='chkAdjuctTotalAmt' value='0' onclick='CalculateTotalAdjustAmt()'   " & IIf(IsReadOnly > 0, " disabled ", "") & " " & IIf(intChkAllPayment > 0, "", "checked") & "  />")
            Response.Write("</td>")
            Response.Write("</tr>")

            For I = 0 To dtInvDtl.Rows.Count - 1
                AmtInInvCurrancy = Val(dtInvDtl.Rows(I).Item("AgentCommissionAmount"))
                strAnchorString = "javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(I).Item("InvHdrID")) & Chr(34) & ")"
                Response.Write("<tr height='18' id='ex" & "CNInvDtl" & "' name='ex" & "CNInvDtl" & "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td width='1%' align='center' valign='top' class='BorderLeftSilver BorderTop BorderRight questext2'>")

                Response.Write("<input type=checkbox id='chkInvoice_" & I & "' name='chkInvoice_" & I & "' value='" & Val(dtInvDtl.Rows(I).Item("IsSelected")) & "' " & IIf(Val(dtInvDtl.Rows(I).Item("IsSelected")) > 0, " checked ", "") & " onclick=javascript:OnChkSelect(this," & I & ")   " & IIf(IsReadOnly > 0, " disabled ", "") & "  />")

                Response.Write("<input type='hidden' id='hdpRowID_" & I & "' name='hdpRowID_" & I & "' value='" & Trim(dtInvDtl.Rows(I).Item("pRowID")) & "' />")
                Response.Write("<input type='hidden' id='hdInvoiceHdrID_" & I & "' name='hdInvoiceHdrID_" & I & "' value='" & Trim(dtInvDtl.Rows(I).Item("InvHdrID")) & "' />")
                Response.Write("<input type='hidden' id='hdCurrID_" & I & "' name='hdCurrID_" & I & "' value='" & Trim(dtInvDtl.Rows(I).Item("CurrencyID")) & "' />")
                Response.Write("<input type='hidden' id='hdCurrDesc_" & I & "' name='hdCurrDesc_" & I & "' value='" & Trim(dtInvDtl.Rows(I).Item("CurrencyDescr")) & "' />")
                Response.Write("</td>")

                AmtInRcptCurrancy = AmtInInvCurrancy - Val(dtInvDtl.Rows(I).Item("RecdTD"))

                AmtTotalBalanceToRecieve = AmtInRcptCurrancy * IIf(dtInvDtl.Rows(I).Item("CurrConv") > 0, dtInvDtl.Rows(I).Item("CurrConv"), 1)

                ' Invoice No.
                Response.Write("<td width='8%' align='left' valign='top' class='BorderTop BorderRight questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(dtInvDtl.Rows(I).Item("InvoiceNo")) & "</a>&nbsp;</td>")

                ' Invoice Date
                Response.Write("<td nowrap width='4%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(I).Item("InvoiceDt"), intDtFormat, True, False) & "</a>&nbsp;</td>")


                ' Invoice Amount
                Response.Write("<td nowrap width='2%' align='right' valign='top' class='BorderTop questext2'>&nbsp;" & Trim(dtInvDtl.Rows(I).Item("CurrencyDescr")) & "</td>")

                Response.Write("<td nowrap width='8%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Format(dtInvDtl.Rows(I).Item("InvAmount"), "##,##0.00") & "</a>&nbsp;</td>")

                ' Invoice Currency for Commission Amount as per Invoice
                Response.Write("<td nowrap width='2%' align='right' valign='top' class='BorderTop questext2'>&nbsp;" & Trim(dtInvDtl.Rows(I).Item("CurrencyDescr")) & "</td>")

                ' Commission Amount as per Invoice
                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' id='txtDtlCommissionAmount_'" & I & "' name='txtDtlCommissionAmount_'" & I & "' value='" & Format(dtInvDtl.Rows(I).Item("AgentCommissionAmount"), "0.00") & "' readOnly class='InputNoBorder questext2' style='width:50px;text-align:right' />")
                Response.Write("</td>")

                ' Recd-T-D
                'Response.Write("<td nowrap width='2%' align='right' valign='top' class='BorderTop questext2'>&nbsp;" & IIf(dtInvDtl.Rows(I).Item("RecdTD") > 0, Trim(dtInvDtl.Rows(I).Item("CurrencyDescr")), "") & "</td>")

                'Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                'Response.Write("<input type='text' id='txtDtlRecdTD' name='txtDtlRecdTD' value='" & IIf(dtInvDtl.Rows(I).Item("RecdTD") > 0, Format(dtInvDtl.Rows(I).Item("RecdTD"), "0.00"), "") & "' " _
                '    & " readOnly class='InputNoBorder questext2' style='width:100%;text-align:right;' />")
                'Response.Write("<input type='hidden' id='hdBalanceToPending_" & I & "' name='hdBalanceToPending_" & I & "' value='" & Val(AmtTotalBalanceToRecieve) & "' />")
                'Response.Write("</td>")


                ' Currency Conversion

                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='hidden' id='hdBalanceToPending_" & I & "' name='hdBalanceToPending_" & I & "' value='" & Math.Round((Val(AmtInRcptCurrancy)), 2) & "' />")
                Response.Write("<input type='text' id='TXTUnitConvRate_" & I & "' name='TXTUnitConvRate_" & I & "' value='" & IIf(dtInvDtl.Rows(I).Item("CurrConv") > 0, dtInvDtl.Rows(I).Item("CurrConv"), 1) & "' readOnly class='InputNoBorder questext2' style='width:40px;text-align:right;' />")
                Response.Write("</td>")

                ' Computed Commission Amount

                Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' id='txtDtlComputedAmount_" & I & "' name='txtDtlComputedAmount_" & I & "' value='" & Format(AmtTotalBalanceToRecieve, "0.00") & "' readOnly class='InputNoBorder questext2' style='width:70px;text-align:right;' />")
                Response.Write("</td>")







                ' Billed Amount
                Response.Write("<td nowrap width='6%' align='center' valign='top' class='yellow BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' id='txtDtlCNAmount_" & I & "' name='txtDtlCNAmount_" & I & "' value='" & Format(dtInvDtl.Rows(I).Item("CommissionAmount"), "0.00") & "' class='InputNoBorder yellow questext2' style='width:70px;text-align:right;' onchange=javascript:ValidPayment(" & I & ") " & IIf(IsReadOnly > 0 Or intChkAllPayment < 1, " readonly ", " ") & " />")
                Response.Write("</td>")

                Response.Write("</tr>")
            Next


            '-------- Total Band ----------------------------------------------
            Response.Write("<tr class='silver Bold'>")
            Response.Write("<td nowrap width='6%' align='center' valign='top' class='BorderRight BorderTopSilver BorderBottomWhite questext2' colspan='7'></td>")
            Response.Write("<td nowrap width='6%' align='center' valign='top' class='BorderRight BorderTopSilver BorderBottomWhite questext2' colspan='1'>Total</td>")
            Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight BorderTopSilver BorderBottomWhite BorderRightSilver questext2' colspan='1'>")
            Response.Write("<input type='text' id='TxtTotalBalance' name='TxtTotalBalance' value='0' readOnly class='InputNoBorder  questext2' style='text-align:right; background: transparent;' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='6%' align='center' valign='top' class='BorderRight BorderTopSilver BorderBottomWhite BorderRightSilver questext2' colspan='1'>")
            Response.Write("<input type='text' id='TxtTotalPayment' name='TxtTotalPayment' value='0' readOnly class='InputNoBorder questext2' style='text-align:right; background: transparent;width:70px;' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr class='silver Bold'>")
            Response.Write("<td nowrap width='6%' align='center' valign='top' class='BorderRight BorderTop questext2' colspan='7'></td>")
            Response.Write("<td nowrap width='6%' align='center' valign='top' class='BorderRight BorderTop questext2' colspan='1'></td>")
            Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRight BorderTop questext2 BorderRightSilver' colspan='1'>")
            Response.Write("Unadjusted Amount")
            Response.Write("</td>")
            Response.Write("<td nowrap width='6%' align='center' valign='top' class='BorderRight BorderTop questext2 BorderRightSilver' colspan='1'>")
            Response.Write("<input type='text' id='TxtUnadjustedAmt' name='TxtUnadjustedAmt' value='0' readOnly class='InputNoBorder questext2' style='text-align:right; background: transparent;width:70px;'  />")
            Response.Write("</td>")
            Response.Write("</tr>")


            Response.Write(" <tr><td class='NinePX BorderTopSilver' colspan='10'>&nbsp;<input id='hdTotalLength' name='hdTotalLength' type='hidden' value='" & Val(dtInvDtl.Rows.Count) & "' /></td></tr>")



            Response.Write("</table>")
        End Sub

        Protected Sub DisplayHTMLTaxesCal(ByVal sSectionName As String)
            Dim intShowNoShow As FrontCommon.FormContentShow
            intShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)
            Response.Write("<table  cellspacing='0' cellpadding='1' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='22'>")

            Response.Write("<td colspan='2' class='BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImg" & sSectionName & "' id='exImg" & sSectionName & "' />")



            Response.Write("&nbsp;<a id='txtCal' name='txtCal' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' style='Font-Weight:" & IIf(intShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";'>")
            Response.Write("Taxes Calculation</a>")
            Response.Write("</td>")



            Response.Write("<td class='BorderLeftSilver BorderTopSilver' id='ex" & sSectionName & "' name='ex" & sSectionName & "' " _
                            & " style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                            & " colspan='2' align='right' class=''>&nbsp;")

            Response.Write("</td>")

            Response.Write("<td align='right' valign='top' class='BorderTopSilver'>")

            Response.Write("<input type='hidden' name='hdID_" & sSectionName & "' id='hdID_" & sSectionName & "' />")
            Response.Write("<input type='hidden' name='hdTxt_" & sSectionName & "' id='hdTxt_" & sSectionName & "' />")
            Response.Write("<input type='hidden' name='hdSave_" & sSectionName & "' id='hdSave_" & sSectionName & "' />")

            Response.Write("<input type='button' name='btnSelected_" & sSectionName & "' id='btnSelected_" & sSectionName & "' " _
                              & " onclick='Section_HelpSelected(" & Chr(34) & sSectionName & Chr(34) & ")' style='width:0px;height:0px;visibility:hidden;' />")

            If IsReadOnly < 1 Then Response.Write("<img title='Add New' style='cursor: pointer' onclick='javascript:jsOpenHelp(" & Chr(34) & "1022" & Chr(34) & "," & Chr(34) & "hdTxt_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "hdID_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "btnSelected_" & sSectionName & "" & Chr(34) & ")' " _
                   & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                   & " alt='Select Taxes Type' name='imgHelp' />&nbsp;")


            Response.Write("<img title='Configuration' style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & "115" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                & " alt='Configure Taxes' name='imgHelp' />")

            Response.Write("</td>")

            Response.Write("</tr>")



            Response.Write("<tr id='ex" & sSectionName & "' name='ex" & sSectionName & "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")

            Response.Write("<td nowrap colspan = '5' align='left' valign='top'>")

            Response.Write("<table id='TBL_" & sSectionName & "' name='TBL_" & sSectionName & "' cellspacing='0' cellpadding='1' width='100%' border='0'></table> ")

            Response.Write("</td>")

            Response.Write("<tr id='ex" & sSectionName & "' name='ex" & sSectionName & "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")

            Response.Write("<td nowrap colspan = '5' align='left' valign='top' class='BorderLeftSilver BorderRightSilver yellow Bold'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'><tr height='22px'>")

            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            Response.Write("&nbsp;Total Value:<input id='txtVPOValue' name='txtVPOValue' value='' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            Response.Write("&nbsp;Tax:<input id='txtVPOTotalTax' name='txtVPOTotalTax' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")


            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            Response.Write("&nbsp;Total Amount:<input id='txtValueTotalAmount' name='txtValueTotalAmount' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")
            Response.Write("</tr></table>")


            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr >")
            Response.Write("<td colspan='5' width='100%' class='BorderTopSilver'>")
            Response.Write("</td></tr>")

            Response.Write("</table>")
            Response.Write("<br>")
        End Sub
        
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCurrencyConversionRate(ByVal strInvCurrID As String, ByVal strDNCurrID As String) As String
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            GetCurrencyConversionRate = Format(POFxn.GetCurrencyConversionRate(strInvCurrID, strDNCurrID), "0.00##")
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region "Get And Save Data "
        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnHdrDirty, blnDtlDirty As Boolean
            Dim strDtlProwID As String
            strDtlProwID = ""

            ' -- Get Form Values to Datatables ----------------------------------------
            blnHdrDirty = GetAgentCommissionNoteHeader()
            blnDtlDirty = GetAgentCreditDetails()
            ' -------------------------------------------------------------------------


            '-- Server Side Validation -----------------------------------------------
            If blnHdrDirty Then
                If CommonFxn.CodeGenerationLogic.IsFeedable("84") Then
                    strQry = " Select pRowID From CANoteHdr " & _
                        " Where pRowID <> '" & strpRowID & "' " & _
                        "       And CompanyID " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", " is null", " = '" & dtHdr.Rows(0).Item("CompanyID") & "'") & " " & _
                        "       And FinYearID " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", " is null", " = '" & dtHdr.Rows(0).Item("FinYearID") & "'") & " " & _
                        "       And CANo = '" & Replace(dtHdr.Rows(0).Item("CANo"), "'", "''") & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count > 0 Then
                        ErrorCode2Msg("Duplicate Agent Commission Note No!")
                        Exit Sub
                    End If
                End If
            End If
            '-------------------------------------------------------------------------

            '======== Save Data ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' -- Save Debit Note Header -----------------------------------------------
            If Trim(strpRowID) = "" And intMode = 0 Then
                strpRowID = CommonFxn.GenerateNewID("CANoteHdr")
                If Trim(dtHdr.Rows(0).Item("CANo")) = "" Then dtHdr.Rows(0).Item("CANo") = FrontObject.removeZeros(strpRowID, 3)
                strQry = "INSERT INTO CANoteHdr(pRowID, LocID, CANo, CADt, CADueDt, CASrNo, FinYearID, AssociateTypeID, AssoID, CurrencyID, CompanyID, BankID, CommissionAmount, CARemarks,TaxAmount,NetAmount, Status,  " & _
                        "   recEnable, recDirty, recAddUser, recAddDt, recUser,recdt)" & _
                        " values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("CANo")), "'", "''") & "' ," & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CADt"), intDtFormat), intDtFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CADueDt"), intDtFormat), intDtFormat) & ", " & _
                        " " & Val(dtHdr.Rows(0).Item("CASrNo")) & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("FinYearID")) & "'") & ", " & _
                        " '" & Trim(dtHdr.Rows(0).Item("AssociateTypeID")) & "' ," & _
                        " '" & Trim(dtHdr.Rows(0).Item("AssoID")) & "' ," & _
                        " '" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "' ," & _
                        " '" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "' ," & _
                        " '" & Trim(dtHdr.Rows(0).Item("BankID")) & "' ," & _
                        " " & Val(dtHdr.Rows(0).Item("CommissionAmount")) & ", " & _
                        " '" & Trim(dtHdr.Rows(0).Item("CARemarks")) & "', " & _
                        " " & Val(dtHdr.Rows(0).Item("TaxAmount")) & ", " & _
                        " " & Val(dtHdr.Rows(0).Item("NetAmount")) & ", " & _
                        " 00,1,1,'" & CommonFxn.User.ID & "', getDate(),'" & CommonFxn.User.ID & "', getDate() ) "

                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "CANoteHdr") < 0 Then
                    ErrorCode2Msg("Could not Insert the  Header Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    strpRowID = ""
                    Exit Sub
                End If
            Else
                strQry = " Update CANoteHdr set " & _
                " CADt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CADt"), intDtFormat), intDtFormat) & ", " & _
                " CommissionAmount = " & Val(dtHdr.Rows(0).Item("CommissionAmount")) & " ," & _
                " TaxAmount = " & Val(dtHdr.Rows(0).Item("TaxAmount")) & " ," & _
                " NetAmount = " & Val(dtHdr.Rows(0).Item("NetAmount")) & " ," & _
                " BankID = '" & Trim(dtHdr.Rows(0).Item("BankID")) & "' ," & _
                " CurrencyID = '" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "' ," & _
                " CARemarks = '" & Trim(dtHdr.Rows(0).Item("CARemarks")) & "' ," & _
                " recUser='" & Trim(CommonFxn.User.ID) & "', recdt=getDate() " & _
                 " Where pRowID = '" & Trim(strpRowID) & "' "
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "CANoteHdr") < 0 Then
                    ErrorCode2Msg("Could not Update Header Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            End If

            '-- Genrate Commission Note No. ------------------------------------------------
            If Not CommonFxn.CodeGenerationLogic.GenerateNumber("84", strpRowID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate Agent Commission Note No!")
                strpRowID = ""
                Exit Sub
            End If

            ' -- Save Dn Details -------------------------------------------------
            If Get_TaxCalculation(strpRowID) Then
                If Not Save_TaxCalculation(strpRowID) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                End If
            End If

            If Not SaveAgentCreditDetails(strpRowID) Then
                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                Exit Sub
            End If

            '' -------------------------------------------------------------------------
            If intMode = 0 Then
                blnRefresh = True : intMode = 1
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "script", " ACN_AfterHeader('" & strpRowID & "','" & strOptionID & "','" & strAssoID & "','" & strCompanyID & "');", True)
            End If

            ' -------------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            ErrorCode2Msg("")
            LoadDataTables()
            blnRefresh = True
        End Sub

        Private Function GetAgentCommissionNoteHeader() As Boolean
            Dim blnDirty As Boolean

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CADt", Trim(Request("txtCADt")), blnDirty, "D")
            If blnDirty Or Trim(dtHdr.Rows(0).Item("FinYearID")) = "" Then
                dtHdr.Rows(0).Item("FinYearID") = CommonFxn.GetFiscalYear(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CADt"), intDtFormat)).Item("FiscalYearID")
                blnDirty = True
            End If
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyID", Trim(Request("hdCompanyID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CANo", Trim(Request("txtAgentRefNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CADt", Trim(Request("txtCADt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CommissionAmount", Val(Request("txtCAAmount")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CARemarks", Trim(Request("txtCARemarks")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CurrencyID", Trim(cboCurrency.SelectedValue), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "NetAmount", Val(Request("TxtTotalPayment")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TaxAmount", Val(Request("txtVPOTotalTax")), blnDirty)
            GetAgentCommissionNoteHeader = blnDirty
        End Function

        Private Function SaveAgentCreditDetails(ByVal strCNHdrID As String) As Boolean
            Dim i As Integer
            Dim strNewRowID, strInvIDs As String

            ' -- Save Invoice Details -------------------------------------------------
            strNewRowID = "" : strInvIDs = ""
            For i = 0 To dtInvDtl.Rows.Count - 1
                If Trim(dtInvDtl.Rows(i).Item("pRowID")) = "" Then
                    If Val(dtInvDtl.Rows(i).Item("IsSelected")) > 0 Then    ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("CANoteDtl")
                        strQry = " INSERT INTO CANoteDtl (pRowID,LocID,CANoteHdrID,InvHdrID ,CurrConv,CalcCAAmount,CAAmount," & _
                            " recEnable,recDirty,recAddUser,recAddDt,recUser,recDt) " & _
                            " Values('" & Trim(strNewRowID) & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strCNHdrID) & "', '" & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & "', " & _
                            " '" & Trim(dtInvDtl.Rows(i).Item("CurrConv")) & "', " & _
                            " " & Val(dtInvDtl.Rows(i).Item("CalcCNAmount")) & ", " & _
                            " " & Val(dtInvDtl.Rows(i).Item("CommissionAmount")) & ", " & _
                            " 1,1,'" & CommonFxn.User.ID & "',getDate(),'" & CommonFxn.User.ID & "',getDate() )"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Insert PO No. " & Trim(dtInvDtl.Rows(i).Item("InvoiceNo")) & " in Agent Commission Payment.")
                            Return False
                        End If
                    End If
                Else
                    If Val(dtInvDtl.Rows(i).Item("IsSelected")) > 0 Then
                        If Val(dtInvDtl.Rows(i).Item("IsSelected")) > 0 Then
                            strQry = " Update CANoteDtl set " & _
                                 " CurrConv = " & Val(dtInvDtl.Rows(i).Item("CurrConv")) & ", " & _
                                 " CalcCAAmount = " & Val(dtInvDtl.Rows(i).Item("CalcCNAmount")) & ", " & _
                                 " CAAmount = " & Val(dtInvDtl.Rows(i).Item("CommissionAmount")) & ", " & _
                                 " recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                                 " Where pRowID = '" & Trim(dtInvDtl.Rows(i).Item("pRowID")) & "' "

                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not update Po NO. " & Trim(dtInvDtl.Rows(i).Item("InvoiceNo")) & " in Agent Commission Payment.")
                                Return False
                            End If
                        End If
                    Else                                                    ' Remove
                        strQry = " Delete CANoteDtl " & _
                             " Where pRowID = '" & Trim(dtInvDtl.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not remove Invoice " & Trim(dtInvDtl.Rows(i).Item("InvoiceNo")) & " from Agent Commission Payment.")
                            Return False
                        End If
                    End If
                End If
            Next
            ' -------------------------------------------------------------------------


            ' -------------------------------------------------------------------------

            Return True
        End Function

        Private Function GetAgentCreditDetails() As Boolean
            Dim arr(), arrRow() As String
            Dim intCounter As Integer
            Dim drDtl() As DataRow

            If Trim(Request("hdSaveInvDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdSaveInvDtl")), "~")

            If IsNothing(arrRow) Then Return False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "|")
                If arr.Length < 4 Then ReDim Preserve arr(4)
                drDtl = dtInvDtl.Select(" pRowID='" & Trim(arr(0)) & "' And InvHdrID='" & Trim(arr(1)) & "'")

                If drDtl.Length > 0 Then
                    drDtl(0).Item("CurrConv") = Val(arr(2))
                    drDtl(0).Item("CalcCNAmount") = Val(arr(3))
                    drDtl(0).Item("CommissionAmount") = Val(arr(4))
                    drDtl(0).Item("IsSelected") = Val(arr(5))
                    GetAgentCreditDetails = True

                End If
            Next
            GetAgentCreditDetails = True
        End Function

        Private Function Get_TaxCalculation(ByVal strpRowIDHdr As String) As Boolean
            Dim A As Integer
            Dim sTaxStr, sMainArr(), sSubArr(), sRow_ID As String
            Dim dr(), Ndr As DataRow : Dim blnDirty As Boolean
            sTaxStr = ""
            sTaxStr = Trim(Request("hdSave_" & strTaxesCalculation & ""))
            If sTaxStr = "" Then Return False
            sMainArr = Split(sTaxStr, "|")
            For A = 0 To sMainArr.Length - 1
                If sMainArr(A) = "" Then Continue For
                sSubArr = sMainArr(A).Split("~")
                If sSubArr.Length < 6 Then Continue For
                sRow_ID = Trim(sSubArr(1))
                If sRow_ID <> "" And sRow_ID.Length = 10 Then
                    dr = dtTaxCalculation.Select("Row_ID = '" & sRow_ID & "'")
                Else
                    dr = dtTaxCalculation.Select("Row_ID = 'N_W'")
                End If


                If dr.Length < 1 Then
                    Ndr = dtTaxCalculation.NewRow()
                    Ndr("Row_ID") = ""
                    Ndr("CNHdr_ID") = strpRowIDHdr
                    Ndr("TaxHeadID") = Trim(sSubArr(2))
                    Ndr("SeqNo") = A + 1
                    Ndr("TaxFormulaType") = Val(sSubArr(3))
                    Ndr("TaxFormulaValue") = Val(sSubArr(4))
                    Ndr("TaxCalculateValue") = Val(sSubArr(5))
                    Ndr("recEnable") = Val(sSubArr(0))
                    Ndr("recDirty") = 1
                    dtTaxCalculation.Rows.Add(Ndr)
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

            Return blnDirty
        End Function

        Private Function Save_TaxCalculation(ByVal sVPOHdr_ID As String) As Boolean
            Dim i, IsSelected As Integer
            Dim strQry, str_RowID, str_TaxRowID As String
            If IsNothing(dtTaxCalculation) Then Return False
            For i = 0 To dtTaxCalculation.Rows.Count - 1
                str_RowID = Trim(dtTaxCalculation.Rows(i).Item("Row_ID"))
                IsSelected = Val(dtTaxCalculation.Rows(i).Item("recEnable"))

                If str_RowID = "" Then
                    If IsSelected < 1 Then Continue For
                    str_TaxRowID = CommonFxn.GenerateNewID("CANoteTaxCalculation")
                    strQry = "Insert into CANoteTaxCalculation (pRowID, LocID, CANoteHdr_ID,TaxHeadID, SeqNo,TaxFormulaType,TaxFormulaValue,TaxCalculateValue, " & _
                       " recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                       " Values( '" & str_TaxRowID & "', " & _
                       " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                       " '" & sVPOHdr_ID & "'," & _
                       " '" & Trim(dtTaxCalculation.Rows(i).Item("TaxHeadID")) & "'," & _
                       " " & Val(dtTaxCalculation.Rows(i).Item("SeqNo")) & ", " & _
                       " '" & Val(dtTaxCalculation.Rows(i).Item("TaxFormulaType")) & "', " & _
                       " '" & Val(dtTaxCalculation.Rows(i).Item("TaxFormulaValue")) & "', " & _
                        " '" & Val(dtTaxCalculation.Rows(i).Item("TaxCalculateValue")) & "', " & _
                       " 1, 1, getDate()," & _
                       " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Tax Calculation Head!")
                        Return False
                    End If
                Else
                    str_TaxRowID = Trim(dtTaxCalculation.Rows(i).Item("Row_ID"))
                    If IsSelected = 1 Then

                        If dtTaxCalculation.Rows(i).Item("recDirty") < 1 Then Continue For

                        strQry = "Update CANoteTaxCalculation Set " & _
                            " SeqNo = " & dtTaxCalculation.Rows(i).Item("SeqNo") & ", " & _
                            " TaxFormulaType = " & dtTaxCalculation.Rows(i).Item("TaxFormulaType") & ", " & _
                            " TaxFormulaValue = " & dtTaxCalculation.Rows(i).Item("TaxFormulaValue") & ", " & _
                            " TaxCalculateValue = " & dtTaxCalculation.Rows(i).Item("TaxCalculateValue") & ", " & _
                            " recEnable=1, recDirty=1,recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(CANoteHdr_ID,'') = '" & sVPOHdr_ID & "'" & _
                            " And pRowID ='" & Trim(str_TaxRowID) & "' "


                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Tax Calculation Head!")
                            Return False
                        End If

                    Else
                        strQry = "Delete From CANoteTaxCalculation  Where Isnull(CANoteHdr_ID,'') = '" & sVPOHdr_ID & "' And pRowID ='" & Trim(str_TaxRowID) & "'  "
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

#Region " Update Status And Delete "
        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnCancel.ServerClick, btnHold.ServerClick, btnRework.ServerClick, btnApprove.ServerClick, btnDelete.ServerClick
            Dim strErrMsg, strStatus As String
            Select Case UCase(sender.id)
                Case "BTNCANCEL"
                    strStatus = "50"
                Case "BTNCLOSE"
                    strStatus = "65"
                Case "BTNHOLD"
                    strStatus = "18"
                Case "BTNAPPROVE"
                    strStatus = "70"
                Case "BTNREADY"
                    strStatus = "20"
                Case "BTNREWORK"
                    strStatus = "00"
                Case "BTNDELETE"
                    strStatus = "90"
                Case Else
                    strStatus = "00"
            End Select

            If strStatus = "90" Then
                strErrMsg = POFxn.RemoveAgentCommissionNote(strpRowID)
            Else
                strErrMsg = POFxn.SaveAgentCommissionNoteStatus(strpRowID, strStatus, Trim(Request("hdCancelReason")))
            End If


            If Trim(strErrMsg) <> "" Then
                ErrorCode2Msg(strErrMsg)
                Exit Sub
            End If

            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--BTNDELETE--", UCase(sender.id)) > 0, 1, 0)

            If intCloseMe = 0 Then LoadDataTables()

            blnRefresh = True
        End Sub
#End Region

#Region "BuildClientSideScript "

        Protected Function BuildClientSideScript_TaxCalcultion() As String
            Dim i As Integer
            Dim strSomeScript As String
            'Page.ClientScript.RegisterClientScriptInclude("VPOCalculation", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/VPOCalculation.js")
            strSomeScript = ""

            strSomeScript &= "SetVPOCalculationVar('" & strTaxesCalculation & "'," & IsReadOnly & ");" & vbNewLine

            If IsNothing(dtTaxCalculation) Then Return strSomeScript
            If dtTaxCalculation.Rows.Count > 0 Then
                For i = 0 To dtTaxCalculation.Rows.Count - 1
                    strSomeScript &= "Section_Add('" & strTaxesCalculation & "',5,1," & IsReadOnly & ", " _
               & " " & Val(dtTaxCalculation.Rows(i).Item("recEnable")) & ", " _
               & " '" & Trim(dtTaxCalculation.Rows(i).Item("Row_ID")) & "', " _
               & " '" & Trim(dtTaxCalculation.Rows(i).Item("TaxHeadID")) & "', " _
               & " '" & FrontObject.FixJSText(dtTaxCalculation.Rows(i).Item("TaxHeadName")) & "', " _
               & " " & Val(dtTaxCalculation.Rows(i).Item("TaxFormulaType")) & ", " _
               & " " & Val(dtTaxCalculation.Rows(i).Item("TaxFormulaValue")) & ", " _
               & " " & Val(dtTaxCalculation.Rows(i).Item("TaxCalculateValue")) & " " _
               & " );" & vbNewLine
                Next
            End If

            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.CreditNoteEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("CreditNotEntryJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/CreditNote/CreditNotEntryJS.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('CreditNoteEntry', CreditNoteEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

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

            sbScript.Append(BuildClientSideScript_Main())

            sbScript.Append(BuildClientSideScript_TaxCalcultion())

            sbScript.Append(" SetTotalValue(); " & vbNewLine)
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

        Protected Function BuildClientSideScript_Main() As String
            Dim sbScript As String = ""
            sbScript &= " function CallSubmitN()" & vbNewLine
            sbScript &= "{" & vbNewLine

            If CommonFxn.CodeGenerationLogic.IsFeedable("84") Then
                sbScript &= " var AutoGenerateNo=GetValueByID('txtCANoteNo'); " & vbNewLine
                sbScript &= "" & vbNewLine
                sbScript &= " if(IsBlank(AutoGenerateNo)) " & vbNewLine
                sbScript &= " { " & vbNewLine
                sbScript &= "" & vbNewLine
                sbScript &= " alert('Enter Commission Note number!'); " & vbNewLine
                sbScript &= "" & vbNewLine
                sbScript &= " return false; " & vbNewLine
                sbScript &= " } " & vbNewLine
            End If

            'Validation For Invoice Selection
            sbScript &= " var Result=0,ML=getInteger(GetValueByID('hdTotalLength')); " & vbNewLine
            sbScript &= " for(var RR=0;RR<ML;RR++) { if( getInteger(GetValueByID('chkInvoice_' +RR, 'nchk')) ){ Result=1;  } }  " & vbNewLine
            sbScript &= " if(Result<1){ alert('Please select at least one invoice detail!'); return false; } " & vbNewLine
            'Validation For Invoice Selection


            sbScript &= " if (! Section_Save('TaxesCalculation', 1) ) { " & vbNewLine
            sbScript &= "  return false; " & vbNewLine
            sbScript &= "  } " & vbNewLine



            sbScript &= "  var GetTValue = getNumeric(GetValueByID('txtCAAmount')); " & vbNewLine
            sbScript &= "  var AdjustAmt=getNumeric(GetTotalValue()); " & vbNewLine
            sbScript &= " if(AdjustAmt>GetTValue) { " & vbNewLine
            sbScript &= " alert('Amount Adjusted is more than the total amount.Please verify!');  " & vbNewLine
            sbScript &= "return false; " & vbNewLine
            sbScript &= " } " & vbNewLine
            sbScript &= "" & vbNewLine
            sbScript &= " if( ! SaveAgentCNDtl() ) { return false; }" & vbNewLine
            sbScript &= "" & vbNewLine
            sbScript &= "" & vbNewLine

            sbScript &= "return true; " & vbNewLine
            sbScript &= "}" & vbNewLine



            sbScript &= " function SaveAgentCNDtl() {" & vbNewLine
            sbScript &= "  var i, str = '', strFldSep = '|'; " & vbNewLine
            sbScript &= " var MaxLength=getInteger(GetValueByID('hdTotalLength')); " & vbNewLine
            'For Loop Start 'chkInvoice_
            sbScript &= " for(var R=0;R<MaxLength;R++) { " & vbNewLine
            sbScript &= " var pRowID=GetValueByID('hdpRowID_'+R); " & vbNewLine
            sbScript &= " var InvHdrID=GetValueByID('hdInvoiceHdrID_'+R); " & vbNewLine
            sbScript &= "  str += (IsBlank(str) ? '' : '~') " & vbNewLine
            sbScript &= "      str += pRowID; //pRowID----0 " & vbNewLine
            sbScript &= "      str += strFldSep + InvHdrID; //InvoiceHdrID----1" & vbNewLine
            sbScript &= "      str += strFldSep + GetValueByID('TXTUnitConvRate_'+R); " & vbNewLine
            sbScript &= "      str += strFldSep + GetValueByID('txtDtlComputedAmount_'+R); " & vbNewLine
            sbScript &= "      str += strFldSep + GetValueByID('txtDtlCNAmount_'+R); " & vbNewLine
            sbScript &= "      str += strFldSep + getInteger(GetValueByID('chkInvoice_' +R, 'nchk'));" & vbNewLine
            sbScript &= "" & vbNewLine
            sbScript &= "}" & vbNewLine
            'For Loop End 
            sbScript &= " " & vbNewLine
            sbScript &= " SetValueByID('hdSaveInvDtl', '', str); " & vbNewLine
            sbScript &= "return true ; }" & vbNewLine


            sbScript &= " function ValidationRule() {" & vbNewLine
            sbScript &= " var Result=0; " & vbNewLine
            sbScript &= " var MaxLength=getInteger(GetValueByID('hdTotalLength')); " & vbNewLine

            sbScript &= "  for(var R=0;R<MaxLength;R++) { " & vbNewLine
            sbScript &= " if( getInteger(GetValueByID('chkInvoice_' +R, 'nchk')) ){ Result=1;  } " & vbNewLine
            sbScript &= " } " & vbNewLine
            sbScript &= "" & vbNewLine
            sbScript &= " if(Result<1){ alert('Please select at least one invoice detail!'); return false; } " & vbNewLine
            sbScript &= " else{ " & vbNewLine
            sbScript &= " var s = confirm('Are you sure to APPROVE the the Agent Commission Payment Note?'); " & vbNewLine
            sbScript &= " if (s == true) { return true;} else{ return false; }  " & vbNewLine
            sbScript &= "}" & vbNewLine

            sbScript &= "}" & vbNewLine

            Return sbScript
        End Function

        Private Sub ErrorCode2Msg(ByVal str0ErrCode As String)
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#End Region
    End Class

End Namespace