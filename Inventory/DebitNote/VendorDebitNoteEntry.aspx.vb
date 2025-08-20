Imports C1.Web.UI.Controls.C1Menu
Imports System.Data.OleDb
Imports System.Collections.Generic

Namespace BuyerEaseBH

    Partial Class VendorDebitNoteEntry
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
        Public strOptionID, strAssoType, strAssoID, strCurrConValue, strpRowID, strInvHdrID, strRemoveStatus, strCompanyID, strDNNoCaption, strProfileFileExtn, strProfileFileType, strLogFileName, strHdrFileLogID As String
        Public strParamString, strQry, strAuditLog, strSearchPageForString As String
        Public intDtFormat, intMode, intCloseMe, intPageSize, intSelectedPage, intTotalPages As Integer
        Public dblTotalCommission, dblTotalComputed As Double
        Public blnRefresh, blnShowClaim, IsPOApprovalEnabled, blnExcelUploadEnable As Boolean

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(VendorDebitNoteEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '------------------------------------------------------------------

            strOptionID = Trim(Request("OptionID"))
            strAssoType = Trim(Request("AssoType"))
            strAssoID = Trim(Request("AssoID"))
            strpRowID = Trim(Request("pRowID"))
            strInvHdrID = Trim(Request("InvHdrID"))
            strCompanyID = Trim(Request("CompanyID"))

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
            strDNNoCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~82~82"))
            blnShowClaim = Val(CommonFxn.GetValidationValue(51)) > 0
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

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

            btnSubmit.Attributes.Add("onclick", "return callSubmit(true)")
            btnSubmitPaging.Attributes.Add("onclick", "return callSubmit(false)")
            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the " & strDNNoCaption & "?');")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the " & strDNNoCaption & "?');")
            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CANCEL the " & strDNNoCaption & "?');")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the " & strDNNoCaption & "?');")
            btnRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to REWORK the " & strDNNoCaption & "?');")

            Me.Title = strDNNoCaption

            ErrorCode2Msg("")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildDocMenu()
            BuildClientSideScript()
        End Sub
        Private Sub BuildDocMenu()
            Dim c1MenuItem As New C1MenuItem

            C1MenuDocPrint.Items.Clear()


            ' --- Save ---------------------------------------
            If btnSubmit.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\icon_Save.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Rework PO -----------------------------------
            If btnRework.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\undo.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Hold ---------------------------------------
            If btnHold.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Hold", "javascript:ClickServerSizeButton(" & Chr(34) & btnHold.ClientID & Chr(34) & ")", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\flag_red.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            '' --- Cancel --------------------------------------
            If btnCancel.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Cancel", "javascript:ClickServerSizeButton(" & Chr(34) & btnCancel.ClientID & Chr(34) & ")", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\BookClosr.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Close --------------------------------------
            If btnClose.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\icon_book.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Delete PO -----------------------------------
            If btnDelete.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\cross.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            '------------------------------------------------

            '' === Print Sub Menu ================================================================
            If Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Print", "", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "sysImages\Print.jpg")
                C1MenuDocPrint.Items.Add(c1MenuItem)

                ' --- Build Menu ---------------------------------
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101, "Debit Note", "javascript:OpenVPDebitNoteReport('VPODNSHEET_BASIC','" & strpRowID & "',0)")
                ' -----------------------------------------------
            End If
            ' ===================================================================================
            C1MenuDocPrint.Visible = C1MenuDocPrint.Items.Count > 0
            C1MenuDocPrint.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strView As String
            Dim blnDelete, blnApprove As Boolean

            If CommonFxn.User.ContactType > 0 Then Return False
            '======== Load Query ==========================================================================
            '-------- Load Header ---------------------------------------------
            strQry = "Select InvHdr.CompanyID, Comp.DisplayName Company, '' pRowID,'' DnNo,'' FinYearID,getDate() DnDt,OrderType=Case InvHdr.OrderType  when '01' then " & _
                " 'Supplier Purchase Order' when '11' then 'Process Order' when '31' then 'Job Work Order' when '36' " & _
                " then 'Internal Work Order' End,Asso.DisplayName Party,'' RefNo,getDate() RefDt,0 Amount,Isnull(InvHdr.InvoiceNO,'') " & _
                " InvoiceNO,InvHdr.VendorID,'' DnRemarks,'00' Status,InvHdr.pRowID InvID,InvHdr.OrderType as VpoType,1 as AutoCompute " & _
                " FROM vPOInvoiceHdr InvHdr  Inner JOin AssoHeader Asso On Asso.pRowId=InvHdr.VendorID " & _
                " Left Join AssoHeader Comp on Comp.pRowID=InvHdr.CompanyID " & _
                " where InvHdr.pRowID not in (Select InvHdrID from VpoDnHdr) And InvHdr.pRowID='" & strInvHdrID & "'" & _
                " Union " & _
                " Select DnHdr.CompanyID, Comp.DisplayName Company,DnHdr.pRowID,Isnull(dnHdr.DnNO,'')DnNO,isnull(Dnhdr.FinYearID,'') FinYearID,dnHdr.DnDt,OrderType=Case dnHdr.VpoType  when '01' then " & _
                " 'Supplier Purchase Order' when '11' then 'Process Order' when '31' then 'Job Work Order' when '36' then " & _
                " 'Internal Work Order' End,AssoParty.DisplayName Party,DnHdr.RefNo,DnHdr.RefDt,DnHdr.DNAmount Amount, " & _
                " Isnull(InvHdr.InvoiceNO,'') InvoiceNO,DnhDr.AssoID VendorID,Dnhdr.DnRemarks,Dnhdr.Status,DnHdr.InvHdrId InvID,dnHdr.VpoType,Isnull(dnHdr.AutoCompute,1) as AutoCompute " & _
                " from VpoDnHdr dnHdr " & _
                " Inner JOin AssoHeader AssoParty On AssoParty.pRowId=dnHdr.AssoID " & _
                " Inner Join vPOInvoiceHdr InvHdr on invHdr.pRowID=DnHdr.InvHdrID " & _
                " Left Join AssoHeader Comp on Comp.pRowID=DnHdr.CompanyID " & _
                " Where DNHdr.InvHdrID = '" & Trim(strInvHdrID) & "' "
                '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
                '==============================================================================================

                '======== Set Add Mode ========================================================================
            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                Ndr = dtHdr.NewRow()
                Ndr.Item("pRowID") = ""
                Ndr.Item("DnNO") = ""
                Ndr.Item("DNDt") = System.DateTime.Now
                Ndr.Item("OrderType") = ""
                Ndr.Item("Party") = ""
                Ndr.Item("RefNo") = ""
                Ndr.Item("RefDt") = DBNull.Value
                Ndr.Item("Amount") = 0
                Ndr.Item("InvoiceNO") = ""
                Ndr.Item("VendorID") = ""
                Ndr.Item("VpoType") = ""
                Ndr.Item("AutoCompute") = 1

                If Trim(strCompanyID) <> "" Then Ndr.Item("CompanyName") = FrontObject.RetrieveInfo("AssoHeader", "pRowID = '" & strCompanyID & "'", "DisplayName")
                    '------------------------------------------------------------------
                dtHdr.Rows.Add(Ndr)
            Else
                intMode = 0

                strAssoID = Trim(dtHdr.Rows(0).Item("VendorID"))
                strCompanyID = Trim(dtHdr.Rows(0).Item("CompanyID"))
                    ' Audit Log
                'strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                'If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                '    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                '    End If
                'strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                End If
                '==============================================================================================

                '======== Set Form Objects ====================================================================
           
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
            blnExcelUploadEnable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
                '==============================================================================================

                '======== Set Form Objects ====================================================================

            btnSubmit.Visible = intMode > 0
            btnDelete.Visible = blnDelete And Trim(strpRowID) <> "" And Val(dtHdr.Rows(0).Item("Status")) < 20
            btnCancel.Visible = blnApprove And Trim(strpRowID) <> "" And Val(dtHdr.Rows(0).Item("Status")) < 20
            btnClose.Visible = blnApprove And Trim(strpRowID) <> "" And Val(dtHdr.Rows(0).Item("Status")) < 20
            btnHold.Visible = blnApprove And Trim(strpRowID) <> "" And Val(dtHdr.Rows(0).Item("Status")) < 20
            btnRework.Visible = blnApprove And Trim(strpRowID) <> "" And Val(dtHdr.Rows(0).Item("Status")) >= 20
                '==============================================================================================

                '======== Load Invoices =======================================================================
                '-------- View for Selected Invoices for the Debit Note -----------
           
            strQry = " Select 0 IsSelected, '' pRowID,InvPoDtl.VpoHdrId, poHdr.IIvPoNo PONO, InvPoDtl.ItemID, " & _
                " ItemDescr = Case When poHdr.VPOTypeID in ('31','36') Then ISNULL(iMst.ItemDescr,'') Else ISNULL(mm.ItemDescr,'') End, IsNull(gdColor.MainDescr,'') " & _
                " Color, '' Size, IsNull(InvPoDtl.InvoiceQty,0) Qty, Isnull(InvPoDtl.InvoicePrice,0) Rate, Isnull(InvPoDtl.TotalAmt,0) Amount, 0 ReceiVedTD " & _
                " From VpoInvoicePoDtl InvPoDtl " & _
                " Inner Join VpoInvoiceHdr invHdr on invHdr.pRowId=InvPoDtl.InvoiceHdrID " & _
                " Left Join vwMaterialMst mm on mm.pRowID=InvPoDtl.ItemID " & _
                " Left Join ItemMst iMst on iMst.pRowID=InvPoDtl.ItemID " & _
                " Left Join VpoHdr poHdr on poHdr.pRowId=InvPoDtl.VpoHdrId " & _
                " Left Join vpoItemDtl poDtl on poDtl.VpoHdrId=poHdr.pRowId and poDtl.ItemId=InvPoDtl.ItemId " & _
                " Left Join GenMst gdColor ON gdColor.GenID = '010' And gdColor.pGenRowID = poDtl.ColorID " & _
                " Where InvPoDtl.ItemId Not In (Select ItemID from VpoDnDtl Inner Join VpoDnHdr On VpoDnHdr.pRowID=VpoDnDtl.VpoDnHdrID " & _
                " and VpoDnHdr.InvHdrID=invHdr.pRowId ) And invHdr.pRowId='" & Trim(strInvHdrID) & "'" & _
                "       UNION       " & _
                " Select 1 IsSelected, DnDtl.pRowID, dndtl.VpoHdrId, DnDtl.PONO, DnDtl.ItemID, " & _
                " ItemDescr = Case When poHdr.VPOTypeID in ('31','36') Then ISNULL(iMst.ItemDescr,'') Else ISNULL(mm.ItemDescr,'') End, IsNull(gdColor.MainDescr,'') Color, " & _
                " Convert(varchar,'') As Size, DnDtl.Qty, DnDtl.Rate,DnDtl.Amount, DnDtl.ReceiVedTD " & _
                " From VPODNDtl DnDtl " & _
                " Inner Join VpoDnHdr DnHdr on DnhDr.pRowID=DnDtl.VPODNHDrID " & _
                " Left Join vwMaterialMst mm on mm.pRowID=DnDtl.ItemID " & _
                " Left Join ItemMst iMst on iMst.pRowID=DnDtl.ItemID " & _
                " Left Join VpoHdr poHdr on poHdr.pRowId=dndtl.VpoHdrId " & _
                " Left Join vpoItemDtl poDtl on poDtl.VpoHdrId=poHdr.pRowId and poDtl.ItemId=DnDtl.ItemId " & _
                " Left Join GenMst gdColor ON gdColor.GenID = '010' And gdColor.pGenRowID = poDtl.ColorID " & _
                " Where DnHdr.InvHdrId='" & Trim(strInvHdrID) & "'"
                '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtInvDtl = DataSet.Tables(0)
                '==============================================================================================

                ' == Put Row Sr No. =========================================================================================
            'Dim intLoop As Integer
            'For intLoop = 0 To dtInvDtl.Rows.Count - 1
            '    dtInvDtl.Rows(intLoop).Item("SrNo") = intLoop
            'Next
                ' ===========================================================================================================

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

            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayPODetails()
            Dim strValue = ""
            Dim TotalAmt As Double = 0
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
            Response.Write("<td colspan='8' class='BorderLeftSilver BorderTopSilver BorderBottomWhite'>")
            Response.Write("<a id='InvoiceDetail' class='questext Bold SmallCaps' href='#Top'>Item Details </a></td>")
            '------------------------------------------------------------------

            ' -- Work on Paging ------------------------------------------------           
            Response.Write("<td  align='Left' class='BorderTopSilver  BorderRightSilver BorderBottomWhite'>")
            
            Response.Write("</td>")
            Response.Write("</tr>")
           

            '-------- Row 1---------------------------------------------------
            Response.Write("<tr height='18'>")
            Response.Write("<td align='center' width='1%' align='center' valign='middle' class='silver BorderLeftSilver BorderBottomSilver Bold XXSmall'>")
            Response.Write("<input type=checkbox id='chkAllInvoice' name='chkAllInvoice' value='1' " & IIf(intMode > 0, " onclick='SelectAllInvoice()' ", " disabled ") & " />")
            Response.Write("</td>")
            Response.Write("<td align='center'  width='15%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>PO No.</td>")
            Response.Write("<td align='center' colspan='3' width='25%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Item Descr</td>")
            'Response.Write("<td align='center' width='15%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Color</td>")
            'Response.Write("<td align='center' width='8%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Size</td>")
            Response.Write("<td align='center' width='8%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>QTY</td>")
            Response.Write("<td align='center' width='8%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Rate</td>")
            Response.Write("<td align='center' width='8%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Amount")
            'If intMode > 0 Then
            '    Response.Write("<br /><input type=checkbox id='chkAutoCompute' name='chkAutoCompute' value='1' " & IIf(dtHdr.Rows(0).Item("AutoCompute") > 0, " checked ", "") & " onclick='AutoComputeCommission()' />")
            'End If
            Response.Write("</td>")
            Response.Write("<td align='center' width='8%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Received-T-D</td>")
            Response.Write("</tr>")
            '------------------------------------------------------------------
            '==============================================================================================

            Dim i, intCount As Integer
            Dim strAnchorString, strAnchorAWBEntry, strAnchorVesselEntry As String
            Dim dblCalcDNAmount, dblDNAmount As Double
            dblCalcDNAmount = 0 : dblDNAmount = 0 : intCount = 0
            For i = intStartRow To intLastRow
                'strAnchorString = "javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & Chr(34) & ")"
                'strAnchorAWBEntry = "javascript:CallForm(" & Chr(34) & "AWB" & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(i).Item("VesselID")) & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(i).Item("AWBID")) & Chr(34) & ")"
                'strAnchorVesselEntry = "javascript:CallForm(" & Chr(34) & "VESSEL" & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(i).Item("VesselID")) & Chr(34) & ")"

                If strSearchPageForString <> "" AndAlso Trim(dtInvDtl.Rows(i).Item("InvNo")) = strSearchPageForString Then
                    Response.Write("<tr class='Bold'>")
                Else
                    Response.Write("<tr>")
                End If

                ' Checkbox
                Response.Write("<td width='1%' align='center' valign='top' class='BorderLeftSilver BorderTop questext2'>")
                Response.Write("<input type=checkbox id='chkInvoice' name='chkInvoice' value='1' " _
                    & " " & IIf((intMode <= 0 And Val(dtHdr.Rows(0).Item("Status")) >= 20), " disabled ", " onclick='SelectInvoice(" & intCount & ")' ") _
                    & " " & IIf(Trim(dtInvDtl.Rows(i).Item("IsSelected")) < 1, "", "checked") & " />")

                Response.Write("</td>")

                ' PO No.
                Response.Write("<td width='15%'  align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='hidden' id='hdVpoHdrID' name='hdVpoHdrID' value='" & Trim(dtInvDtl.Rows(i).Item("VpoHdrId")) & "' />")
                Response.Write("<input type='hidden' id='hdPONO' name='hdPONO' value='" & Trim(dtInvDtl.Rows(i).Item("PONO")) & "' />")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(dtInvDtl.Rows(i).Item("PONO")) & "</a>&nbsp;</td>")

               
                ' Item Descr
                Response.Write("<td nowrap width='25%' colspan='3' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='hidden' id='hdItemID' name='hdItemID' value='" & Trim(dtInvDtl.Rows(i).Item("ItemID")) & "' />")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & dtInvDtl.Rows(i).Item("ItemDescr") & "</a>&nbsp;</td>")

                '' Color
                'Response.Write("<td nowrap width='15%'  align='left' valign='top' class='BorderRight BorderTop questext2'>")
                'Response.Write("<a class='questions' href='" & strAnchorString & "'>" & dtInvDtl.Rows(i).Item("Color") & "</a>&nbsp;</td>")

                '' Size
                'Response.Write("<td nowrap width='8%'  align='left' valign='top' class='BorderRight BorderTop questext2'>")
                'Response.Write("<a class='questions' href='" & strAnchorString & "'>" & dtInvDtl.Rows(i).Item("Size") & "</a>&nbsp;</td>")

                ' QTY
                Response.Write("<td nowrap width='8%'  align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' id='txtDtlDNQty' name='txtDtlDNQty' value='" & Val(dtInvDtl.Rows(i).Item("Qty")) & "' onblur='checkMoney(this,0)' onchange='AutoComputeCommission()'  class='InputNoBorder questext2' style='width:80px;text-align:right' /></td>")

                ' Rate
                Response.Write("<td nowrap width='8%'  align='left' valign='top' class='BorderRight BorderTop questext2'>")
                'Response.Write("<input type='hidden' id='hdRate' name='hdRate' value='" & Math.Round(dtInvDtl.Rows(i).Item("Rate"), 2) & "' />")
                Response.Write("<input type='text' id='hdRate' name='hdRate' value='" & Math.Round(dtInvDtl.Rows(i).Item("Rate"), 2) & "' onblur='checkMoney(this,0)' onchange='AutoComputeCommission()' class='InputNoBorder questext2' style='width:80px;text-align:right' />")
                'Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Math.Round(dtInvDtl.Rows(i).Item("Rate"), 2) & "</a>&nbsp;</td>")

                ' Amount
                Response.Write("<td nowrap width='8%'  align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' id=id='txtDtlDNAmount_" & i & "' name='txtDtlDNAmount' Readonly value='" & IIf(Trim(dtInvDtl.Rows(i).Item("IsSelected")) < 1, "", Math.Round(dtInvDtl.Rows(i).Item("Amount"), 2)) & "'  " & IIf(dtHdr.Rows(0).Item("AutoCompute") > 0, "readonly", "") & " onchange='javascript:CalcTotalCalcDNAmount()' class='InputNoBorder questext2' style='width:100px;text-align:right' /></td>")


                
                ' Recd-T-D
                Response.Write("<td nowrap width='8%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' id='txtReceivedTD' name='txtReceivedTD' value='' readOnly class='InputNoBorder' style='width:100%;text-align:right' />")
                Response.Write("</td>")
                Response.Write("</tr>")
                intCount += 1
                TotalAmt += IIf(Trim(dtInvDtl.Rows(i).Item("IsSelected")) < 1, 0.0, Math.Round(dtInvDtl.Rows(i).Item("Amount"), 2))
            Next
            '------------------------------------------------------------------

            '-------- Total Band ----------------------------------------------
            Response.Write("<tr class='silver Bold'>")
            Response.Write("<td width='82%' colspan='5' align='left' valign='middle' class='BorderLeftSilver BorderRightWhite BorderTop BorderBottomSilver questext2'>&nbsp;&nbsp;")
            Response.Write("&nbsp;</td>")

            '  Qty
            Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRightWhite BorderTop BorderBottomSilver questext2'>")
            Response.Write("<input type='text' id='txtTotalQty' name='txtTotalQty' value='' readOnly class='InputNoBorder silver questext2 Bold' style='width:100%;text-align:right' />")
            Response.Write("</td>")


            Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRightWhite BorderTop BorderBottomSilver questext2'>")
            Response.Write("</td>")

            '  Amount
            Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRightWhite BorderTop BorderBottomSilver questext2'>")
            Response.Write("<input type='text' id='txtTotalAmt' name='txtTotalAmt' value='" & Math.Round(TotalAmt, 2) & "' readOnly class='InputNoBorder silver questext2 Bold' style='width:100%;text-align:right' />")
            Response.Write("</td>")
            ' Recd-T-D
            Response.Write("<td nowrap width='6%' align='right' valign='top' class='BorderRightSilver BorderTop BorderBottomSilver questext2'>")
            Response.Write("<input type='text' id='txtTotalReceivedTD' name='txtTotalReceivedTD' value='' readOnly class='InputNoBorder silver questext2 Bold' style='width:100%;text-align:right' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            '-------

            Response.Write(" <tr><td class='NinePX' colspan='11'>&nbsp;</td></tr>")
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
                If CommonFxn.CodeGenerationLogic.IsFeedable("82") Then
                    strQry = " Select pRowID From VpoDNHdr " & _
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

            ' -- Save Debit Note Header -----------------------------------------------
            If Trim(strpRowID) = "" Then
                strpRowID = CommonFxn.GenerateNewID("VpoDNHdr")
                If Trim(dtHdr.Rows(0).Item("DNNo")) = "" Then dtHdr.Rows(0).Item("DNNo") = FrontObject.removeZeros(strpRowID, 3)
                strQry = "INSERT INTO VPODNHdr (pRowID,LocID,DNNo,DNDt,InvHdrID,FinYearID,VPOType,AssoID,CompanyID,DNAmount, " & _
                        " DNRemarks,RefNo,AutoCompute,RefDt,recEnable ,recDirty,recAddUser,recAddDt,recUser,recDt)" & _
                        " values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("DNNo")), "'", "''") & "' ," & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt"), intDtFormat), intDtFormat) & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("InvID")), "'", "''") & "' ," & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("FinYearID")) & "'") & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("VpoType")), "'", "''") & "' ," & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("VendorID")), "'", "''") & "' ," & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("CompanyID")), "'", "''") & "' ," & _
                        " " & Val(dtHdr.Rows(0).Item("Amount")) & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("DNRemarks")), "'", "''") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("RefNo")), "'", "''") & "' ," & _
                        " " & Val(dtHdr.Rows(0).Item("AutoCompute")) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefDt"), intDtFormat), intDtFormat) & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "', getDate(),'" & CommonFxn.User.ID & "', getDate()) "
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "VpoDNHdr") < 0 Then
                    ErrorCode2Msg("Could not Insert the  Header Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    strpRowID = ""
                    Exit Sub
                End If
               
                ' -- Genrate Commission Note No. ------------------------------------------------
                If Not CommonFxn.CodeGenerationLogic.GenerateNumber("82", strpRowID) Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Generate " & Trim(strDNNoCaption) & "!")
                    strpRowID = ""
                    Exit Sub
                End If
                ' -------------------------------------------------------------------------------
            ElseIf blnHdrDirty Then
                strQry = " Update VPODNHdr set " & _
                    " DNNo = '" & Replace(Trim(dtHdr.Rows(0).Item("DNNo")), "'", "''") & "' ," & _
                    " RefNo = '" & Replace(Trim(dtHdr.Rows(0).Item("RefNo")), "'", "''") & "' ," & _
                    " DNDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt"), intDtFormat), intDtFormat) & ", " & _
                    " FinYearID = " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("FinYearID")) & "'") & ", " & _
                    " RefDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefDt"), intDtFormat), intDtFormat) & ", " & _
                    " DNAmount = " & Val(dtHdr.Rows(0).Item("Amount")) & ", " & _
                    " DNRemarks = '" & Replace(Trim(dtHdr.Rows(0).Item("DNRemarks")), "'", "''") & "', " & _
                    " AutoCompute = " & Val(dtHdr.Rows(0).Item("AutoCompute")) & ", " & _
                    " recUser='" & Trim(CommonFxn.User.ID) & "', recdt=getDate() " & _
                    " Where pRowID = '" & Trim(strpRowID) & "' "
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "DNHdr") < 0 Then
                    ErrorCode2Msg("Could not Update Header Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If

            End If
            ' -------------------------------------------------------------------------

            ' -- Save Dn Details -------------------------------------------------
            If Not SaveDebitDetails(strpRowID) Then
                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

           
            ' -------------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            '==============================================================================================
            If UCase(sender.id) = "BTNSUBMIT" Then intSelectedPage = 0
            ErrorCode2Msg("")
            LoadDataTables()
            blnRefresh = True
        End Sub
        Private Function GetDebitHeader() As Boolean
            Dim blnDirty As Boolean

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DNDt", Trim(Request("txtDNDt")), blnDirty, "D")
            If blnDirty Or Trim(dtHdr.Rows(0).Item("FinYearID")) = "" Then
                dtHdr.Rows(0).Item("FinYearID") = CommonFxn.GetFiscalYear(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DNDt"), intDtFormat)).Item("FiscalYearID")
                blnDirty = True
            End If
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DNNo", Trim(Request("txtDNNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DNRefNo", Trim(Request("txtDNRefNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DNDt", Trim(Request("txtDNDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Amount", Val(Request("txtDNAmount")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DNRemarks", Trim(Request("txtDNRemarks")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RefDt", Trim(Request("txtRefDt")), blnDirty, "D")
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AutoCompute", Val(Request("chkAutoCompute")), blnDirty)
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
                If Trim(dtInvDtl.Rows(i).Item("pRowID")) = "" Then

                    If Val(dtInvDtl.Rows(i).Item("IsSelected")) > 0 Then    ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("VPoDNDtl")
                        strQry = " INSERT INTO VPODNDtl (pRowID,LocID,VPODNHdrID,VPOHdrID ,PONO,ItemID,QTY ,Rate ,Amount ," & _
                            " recEnable,recDirty,recAddUser,recAddDt,recUser,recDt,ReceivedTD) " & _
                            " Values('" & Trim(strNewRowID) & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strDNHdrID) & "', '" & Trim(dtInvDtl.Rows(i).Item("VpoHdrId")) & "', " & _
                            " '" & Trim(dtInvDtl.Rows(i).Item("PONO")) & "', " & _
                            " '" & Trim(dtInvDtl.Rows(i).Item("ItemID")) & "', " & _
                            " " & Val(dtInvDtl.Rows(i).Item("QTY")) & ", " & _
                            " " & Val(dtInvDtl.Rows(i).Item("Rate")) & ", " & _
                            " " & Val(dtInvDtl.Rows(i).Item("Amount")) & ", " & _
                            " 1,1,'" & CommonFxn.User.ID & "',getDate(),'" & CommonFxn.User.ID & "',getDate()," & _
                            " " & Val(dtInvDtl.Rows(i).Item("ReceivedTD")) & ") "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Insert PO No. " & Trim(dtInvDtl.Rows(i).Item("PONO")) & " in Debit Note Details.")
                            Return False
                        End If
                    End If
                Else
                    If Val(dtInvDtl.Rows(i).Item("IsSelected")) > 0 Then     ' By Vijay 2015-06-05
                        If dtInvDtl.Columns.Contains("InvHdrID") Then
                            strInvIDs &= IIf(Trim(strInvIDs) = "", "", ", ") & "'" & Trim(dtInvDtl.Rows(i).Item("InvHdrID")) & "'" ' Make the changes on 16-Aug-2011 for make the Commission Include all Invoice.
                        End If
                        If Val(dtInvDtl.Rows(i).Item("IsSelected")) > 0 Then
                            strQry = " Update VpoDNDtl set " & _
                                 " QTY = " & Val(dtInvDtl.Rows(i).Item("QTY")) & ", " & _
                                 " Rate = " & Val(dtInvDtl.Rows(i).Item("Rate")) & ", " & _
                                 " Amount = " & Val(dtInvDtl.Rows(i).Item("Amount")) & ", " & _
                                 " ReceivedTD = " & Val(dtInvDtl.Rows(i).Item("ReceivedTD")) & ", " & _
                                 " recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                                 " Where pRowID = '" & Trim(dtInvDtl.Rows(i).Item("pRowID")) & "' " & _
                                 "          And VPOHdrID = '" & Trim(dtInvDtl.Rows(i).Item("VpoHdrId")) & "' " & _
                                 "          And VPODNHdrID = '" & Trim(strDNHdrID) & "' " & _
                                 "          And ItemID = '" & Trim(dtInvDtl.Rows(i).Item("ItemID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not update Po NO. " & Trim(dtInvDtl.Rows(i).Item("PONO")) & " in Debit Note Details.")
                                Return False
                            End If
                        End If
                    Else                                                    ' Remove
                        strQry = " Delete VpoDNDtl " & _
                             " Where pRowID = '" & Trim(dtInvDtl.Rows(i).Item("pRowID")) & "' " & _
                             "          And VPOHdrID = '" & Trim(dtInvDtl.Rows(i).Item("VpoHdrId")) & "' " & _
                             "          And VPODNHdrID = '" & Trim(strDNHdrID) & "' " & _
                             "          And ItemID = '" & Trim(dtInvDtl.Rows(i).Item("ItemID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not remove Invoice " & Trim(dtInvDtl.Rows(i).Item("InvNo")) & " from Commission Note Details.")
                            Return False
                        End If
                    End If
                    End If
            Next
            ' -------------------------------------------------------------------------

           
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
                If arr.Length < 7 Then ReDim Preserve arr(5)
                drDtl = dtInvDtl.Select("VPOHdrID='" & Trim(arr(0)) & "' And ItemID='" & arr(2) & "'")

                If drDtl.Length > 0 Then
                    If drDtl(0).Item("ReceivedTD") <> Val(arr(6)) Or drDtl(0).Item("IsSelected") <> Val(arr(7)) _
                        Or drDtl(0).Item("Qty") <> Val(arr(3)) Or drDtl(0).Item("Rate") <> Val(arr(4)) Or drDtl(0).Item("Amount") <> Val(arr(5)) Then

                        drDtl(0).Item("PONO") = arr(1)
                        drDtl(0).Item("ItemID") = arr(2)
                        drDtl(0).Item("Qty") = Val(arr(3))
                        drDtl(0).Item("Rate") = Val(arr(4))
                        drDtl(0).Item("Amount") = Val(arr(5))
                        drDtl(0).Item("ReceiVedTD") = Val(arr(6))
                        drDtl(0).Item("IsSelected") = Val(arr(7))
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
            strErrMsg = POFxn.SaveVendoDebitNoteStatus(strpRowID, IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNCLOSE", "65", IIf(UCase(sender.id) = "BTNHOLD", "20", "00"))))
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
            strTemp = POFxn.RemoveDeVendorbitNote(strpRowID)
            ErrorCode2Msg(strTemp)
            intCloseMe = IIf(Trim(strTemp) <> "", 0, 1)
            blnRefresh = intCloseMe = 1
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


            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VENDORDEBITNOTEENTRY', VendorDebitNoteEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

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
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

    End Class
End Namespace