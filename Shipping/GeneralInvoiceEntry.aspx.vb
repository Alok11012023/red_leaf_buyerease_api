
Imports C1.Web.UI.Controls.C1Menu
Imports System.Reflection
Namespace BuyerEaseBH

    Partial Class GeneralInvoiceEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtDetail, dtFormConfig, dtModLog, dt_TaxCalculation As DataTable
        Public strVPOTypeID, strpRowID, strIIVPONo As String
        Public strOptionID, strQry, strAssoType, strCommunityID As String
        Public intDtFormat, intMode, intCloseMe, iReadonly, intAutoInvoice As Integer
        Public blnRefresh, blnShowCommercialInfo, blnShowCustomer, blnShowVendor, IsVPOApprovalEnabled, blnItemDirty, IsAutoInvoice As Boolean
        Public intExShowNoShow As BuyerEaseBH.FrontCommon.FormContentShow
        Public strTaxesCalculation As String = "TaxesCalculation"
        Public strtempinv, strinvDate, strPayDueDate, strInvDes, strRemark, strVendorInv, strInvNo As String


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

#Region " Page Load"

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(GeneralInvoiceEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strVPOTypeID = 0 'Use For General Invoice TypeId
            intMode = Trim(Request("intmode"))
            If Trim(Request("hdInvRowID")) <> "" Then strpRowID = Trim(Request("hdInvRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Not IsPostBack Then
                FrontObject.FillCompany(cboCompany) '' Bind Company
            End If
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()
            Me.Title = "General Invoice Entry/Details"

            IsAutoInvoice = CommonFxn.CodeGenerationLogic.IsFeedable("70") ''false_NonFeedable ~ true Feedable

            ''Js Attributes Added 

            btnSubmit.Attributes.Add("onclick", "return callSubmit()")

            '' btnCancel.Attributes.Add("onclick", "return CancelPO('" & btnCancel.ClientID & "')")
            '' btnSetCancel.Attributes.Add("onclick", "return CancelPO('" & btnSetCancel.ClientID & "')")

            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the General Invoice and General Invoice item(s) ') ")
            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the work for General Invoice and General Invoice item(s) ') ")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the General Invoice and General Invoice item(s) ') ")
            btnApprove.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to APPROVE & LOCK the General Invoice and General Invoice item(s) ') ")
            btnSetDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the selected item(s) ') ")

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
        dtFormConfig = FrontObject.GetFormConfig("GENERALINVOICEENTRY")
            '' If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("NEWINVOICEENTRY")
            ' ----- Load Documents Menu ----------------------------------------
            BuildDocMenu()
            ' ------------------------------------------------------------------
            BuildClientSideScript()

        End Sub

#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            ' ======== Load Header ===============================================================
            strQry = "  Select ISNULL(pRowID, '') As pRowID, ISNULL(InvoiceNo,'') As InvoiceNo, ISNULL(InvoiceDate,'') As InvoiceDate, ISNULL(CompanyID,'') As CompanyID, " & _
                     "  ISNULL(invoiceDescription,'') As invoiceDescription, ISNULL(tempInvoiceNo,'') As tempInvoiceNo, ISNULL(VendorInvoiceNo,'') As VendorInvoiceNo, " & _
                     "  ISNULL(TaxAmount,0) As TaxAmount, ISNULL(Remarks,'') As Remarks, ISNULL(Status, '') As Status, " & _
                     "  RecEnable, recDirty, PmtDueDt From VpoInvoiceHdr Where pRowID = '" & strpRowID & "' And AssoType='0' "

            '-------- Load Item Details ---------------------------------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select ISNULL(InvDtl.pRowID, '') As pRowID, ISNULL(InvDtl.PurchaseOrderNo,'') As PurchaseOrderNo, ISNULL(InvDtl.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(Ref.OrderRefNo,'') As OrderRefNo, ISNULL(InvDtl.OrderQty,0) As OrderQty,ISNULL(InvDtl.ItemPrice,0) As ItemPrice, " & _
                " ISNULL(InvDtl.TotalAmt,0) As TotalAmt,  ISNULL(InvDtl.UnitID,'') As  UnitID, ISNULL(Gen.Abbrv, ISNULL(Gen.Maindescr,'')) As UnitDescr,isnull(Ref.RefNo,'')RefNo,isnull(Ref.RefType,'')RefType , InvDtl.RecEnable, " & _
                " InvDtl.recDirty from VpoInvoicePODtl InvDtl Left join VpoInvoiceHdr InvHdr on  InvHdr.prowID = InvDtl.InvoiceHdrID left join VPOInvoiceRefDtl as Ref on Ref.pRowID=InvDtl.pRowID and Ref.InvoiceHdrID=InvDtl.InvoiceHdrID  " & _
                " Left Join Genmst Gen on Gen.pGenRowID = InvDtl.UnitID   " & _
                "  where InvHdr.AssoType='0' And InvDtl.InvoiceHdrID = '" & Trim(strpRowID) & "' "
            '------------------------------------------------------------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select VTax.pRowID As pRowID, Isnull(VTax.InvoiceHdrID,'') As InvoiceHdrID, VTax.TaxHeadID, Isnull(MainDescr,'') As TaxHeadName, " & _
                " Isnull(VTax.SeqNo,0) As SeqNo, Isnull(VTax.TaxFormulaType,0) As TaxFormulaType, " & _
                " Isnull(VTax.TaxFormulaValue,0) As TaxFormulaValue, Isnull(TaxCalculateValue,0) As TaxCalculateValue, VTax.recEnable, VTax.recDirty from VPOInvoiceTaxdtl VTax " & _
                " Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID   " & _
                " Where Gen.GenID='115' And VTax.recEnable=1" & _
                " And Isnull(VTax.InvoiceHdrID,'')='" & Trim(strpRowID) & "' "


            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) Then Return False
            dtHdr = DataSet.Tables(0) '' For Header

            ''        Public strtempinv, strinvDate, strInvDes, strRemark, strVendorInv, strInvNo As String

            If dtHdr.Rows.Count > 0 Then

                strtempinv = dtHdr.Rows(0).Item("tempInvoiceNo")
                strinvDate = dtHdr.Rows(0).Item("InvoiceDate")
                strInvDes = dtHdr.Rows(0).Item("invoiceDescription")
                strRemark = dtHdr.Rows(0).Item("Remarks")
                strVendorInv = dtHdr.Rows(0).Item("VendorInvoiceNo")
                strInvNo = dtHdr.Rows(0).Item("InvoiceNo")
                strPayDueDate = IIf(IsDBNull(dtHdr.Rows(0).Item("PmtDueDt")), "", dtHdr.Rows(0).Item("PmtDueDt"))
                If Not IsPostBack Then cboCompany.SelectedValue = dtHdr.Rows(0).Item("CompanyID")

            End If

            dtDetail = DataSet.Tables(1) '' For Item
            dt_TaxCalculation = DataSet.Tables(2) '' For Tax
            CheckMode()
            Return True
        End Function


        Private Sub CheckMode()
            FrontObject = New FrontCommon(CommonFxn)
            Dim blnEdit, blnApprove, blnDelete, blnHold, blnClose As Boolean


            'blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") 'Edit
            'blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") 'Approval
            'blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") 'Delete

            ' ''********************************************Set Visiblity********************************************''
            'btnSubmit.Visible = blnEdit
            'btnApprove.Visible = blnApprove
            'btnDelete.Visible = blnDelete
            'btnRework.Visible = blnEdit
            'btnCancel.Visible = blnEdit
            'btnHold.Visible = blnEdit
            'btnClose.Visible = blnEdit
            'btnSetDelete.Visible = blnDelete


            ' --------------------------------------------------------------------------------
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") 'Edit
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnHold = blnApprove : If Not blnHold Then blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
            blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
           
            ' --------------------------------------------------------------------------------

            '' Status : 00_Open_65_Close_50_Cancel_20_Hold_70_Approve
            btnSubmit.Visible = blnEdit
            btnDelete.Visible = blnDelete And Val(dtHdr.Rows(0).Item("Status")) < 40 ''Delete
            btnCancel.Visible = blnApprove And (Val(dtHdr.Rows(0).Item("Status")) < 40 Or Val(dtHdr.Rows(0).Item("Status")) >= 70) ''Cancel
            btnClose.Visible = blnApprove And (Val(dtHdr.Rows(0).Item("Status")) < 40 Or Val(dtHdr.Rows(0).Item("Status")) >= 70) And (blnClose) ''Close
            btnHold.Visible = blnHold And (Val(dtHdr.Rows(0).Item("Status")) < 20 Or Val(dtHdr.Rows(0).Item("Status")) >= 70) ''Hold
            btnApprove.Visible = blnApprove And Val(dtHdr.Rows(0).Item("Status")) <= 20 ''Approve
            btnRework.Visible = (blnHold And Val(dtHdr.Rows(0).Item("Status")) = 20) Or (blnApprove And Val(dtHdr.Rows(0).Item("Status")) > 20)
            ' -------------------------------------------------------------------------------------------------------


        End Sub

#End Region

#Region "Get Value and set in DataTable and insert in Database"

        ''Get Set Value for Invoice Header
        Private Function GetGeneralHeader() As Boolean
            Dim blnDirty As Boolean


            ''Get Value and set in DataTable
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InvoiceNo", Trim(Request("txtInvNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InvoiceDate", Trim(Request("txtInvDate")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "invoiceDescription", Trim(Request("txtInvDes")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyID", cboCompany.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "tempInvoiceNo", Trim(Request("txttempInvNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Trim(Request("txtRemarks")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorInvoiceNo", Trim(Request("txtVendorInvoiceNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TaxAmount", Trim(Request("txtVPOTotalTax")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PmtDueDt", Trim(Request("txtPayDueDate")), blnDirty, "D")
            ''---------------------------------------------

            If blnDirty Then Return True
            Return False

        End Function

        '' Get set Value for Invoice Detail
        Private Sub GetGeneralItemDetail()

            Dim arrItemDtl(), arrOneItemDtl() As String
            Dim dr(), drnew As DataRow
            Dim i As Integer

            If Trim(Request("hdSaveItemDtl")) = "" Then Exit Sub
            arrItemDtl = Split(Trim(Request("hdSaveItemDtl")), "|~!")
            If IsNothing(arrItemDtl) Then Exit Sub

            For i = 0 To arrItemDtl.Length - 1
                If arrItemDtl(i) = "" Then Continue For
                arrOneItemDtl = Split(arrItemDtl(i), "!~|")

                dr = dtDetail.Select("prowID='" & Trim(arrOneItemDtl(0)) & "'")
                If dr.Length > 0 Then '' For Existing Value
                    dr(0)("prowID") = arrOneItemDtl(0)
                    dr(0)("PurchaseOrderNo") = arrOneItemDtl(1)
                    dr(0)("ItemDescr") = arrOneItemDtl(2)
                    dr(0)("RefNo") = arrOneItemDtl(3)
                    dr(0)("OrderQty") = arrOneItemDtl(4)
                    dr(0)("ItemPrice") = arrOneItemDtl(5)
                    dr(0)("TotalAmt") = arrOneItemDtl(6)
                    dr(0)("UnitID") = arrOneItemDtl(7)
                    dr(0)("RefType") = arrOneItemDtl(8)
                    dr(0)("recDirty") = 1
                    dr(0)("recEnable") = 1
                    dtDetail.AcceptChanges()
                    blnItemDirty = True
                Else '' For Add New value
                    drnew = dtDetail.NewRow()
                    drnew.Item("prowID") = "NEW" & i
                    drnew.Item("PurchaseOrderNo") = arrOneItemDtl(1)
                    drnew.Item("ItemDescr") = arrOneItemDtl(2)
                    drnew.Item("RefNo") = arrOneItemDtl(3)
                    drnew.Item("OrderQty") = arrOneItemDtl(4)
                    drnew.Item("ItemPrice") = arrOneItemDtl(5)
                    drnew.Item("TotalAmt") = arrOneItemDtl(6)
                    drnew.Item("UnitID") = arrOneItemDtl(7)
                    drnew.Item("RefType") = arrOneItemDtl(8)
                    drnew.Item("recDirty") = 1
                    drnew.Item("recEnable") = 1
                    dtDetail.Rows.Add(drnew)
                    dtDetail.AcceptChanges()
                    blnItemDirty = True
                End If
            Next
            ''Return False
        End Sub

        '' Insert Value in Invoice Header
        Private Function SaveInvoiceHeader(ByVal strProwID As String) As Boolean

            Dim dTxAmt As Double
            dTxAmt = 0
            dTxAmt = Convert.ToDouble(Trim(dtHdr.Rows(0).Item("TaxAmount"))) '' Convert Amount

            strQry = " UPDATE VpoInvoiceHdr SET "
            strQry &= " InvoiceNo = '" & dtHdr.Rows(0).Item("InvoiceNo") & "', " & _
             "InvoiceDate= " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvoiceDate"))) & ", " & _
                " CompanyID = '" & dtHdr.Rows(0).Item("CompanyID") & "', " & _
                " invoiceDescription = '" & dtHdr.Rows(0).Item("invoiceDescription") & "', " & _
                " tempInvoiceNo = '" & dtHdr.Rows(0).Item("tempInvoiceNo") & "', " & _
                " VendorInvoiceNo = '" & dtHdr.Rows(0).Item("VendorInvoiceNo") & "', " & _
                " TaxAmount = " & dtHdr.Rows(0).Item("TaxAmount") & ", " & _
                " Remarks = '" & dtHdr.Rows(0).Item("Remarks") & "', " & _
                " recEnable = '" & dtHdr.Rows(0).Item("recEnable") & "', " & _
                " recDirty = '" & dtHdr.Rows(0).Item("recDirty") & "', " & _
                " recUser = '" & CommonFxn.User.ID & "', " & _
                " recDt = getdate(), " & _
                " Status = '" & dtHdr.Rows(0).Item("status") & "', " & _
                " PmtDueDt= " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PmtDueDt"))) & _
                " WHERE pRowID = '" & Trim(strProwID) & "' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Invoice Header!!")
                Return False
            End If
            Return True
        End Function

        ''Insert Value in Invoice Details
        Private Function SaveInvoiceItem() As Boolean
            Dim strpNewRowID, strpNewProcRowID, strQry, strUpdQry, strItemUpdate, Row_Flag As String
            Dim intLoop As Integer

            strpNewRowID = ""
            strpNewProcRowID = ""
            strItemUpdate = ""

            For intLoop = 0 To dtDetail.Rows.Count - 1

                If intMode = 1 Or dtDetail.Rows(intLoop).Item("recDirty") = 1 Then
                    ''******* Check Item Exist *********'
                    strUpdQry = "Select pRowID From VpoInvoicePODtl " & _
                  " Where InvoiceHdrID = '" & strpRowID & "' " & _
                  "        And pRowID = '" & dtDetail.Rows(intLoop).Item("prowID") & "' "
                    DataSet = CommonFxn.GetData(strUpdQry)
                    ''******* Check Item Exist *********'

                    If DataSet.Tables(0).Rows.Count < 1 Then
                        ''******* Identify Existing Item or New Item *********'
                        Row_Flag = dtDetail.Rows(intLoop).Item("prowID")
                        ''****************'
                        If Row_Flag.Substring(0, 3) = "NEW" Then
                            strpNewRowID = CommonFxn.GenerateNewID("VpoInvoicePODtl")
                            ''******* Insert item in Hdr Table *********'

                            strQry = "Insert into VpoInvoicePODtl " & _
                                        " (pRowID, LocID, InvoiceHdrID, PurchaseOrderNo, OrderRefNo, ItemDescr, OrderQty, ItemPrice, TotalAmt, " & _
                                        " VPOitemDtlID, VPOHdrID, ItemID, UnitID,RefType, recEnable, recDirty, recAddUser, recAddDt, recUser, recDt) " & _
                                        " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                        " '" & strpRowID & "', " & _
                                        " '" & dtDetail.Rows(intLoop).Item("PurchaseOrderNo") & "'" & ", " & _
                                        " '" & dtDetail.Rows(intLoop).Item("RefNo") & "', " & _
                                        " '" & Replace(dtDetail.Rows(intLoop).Item("ItemDescr"), "'", "''") & "', " & _
                                        " '" & dtDetail.Rows(intLoop).Item("OrderQty") & "', " & _
                                        " " & dtDetail.Rows(intLoop).Item("ItemPrice") & " , " & _
                                        " " & dtDetail.Rows(intLoop).Item("TotalAmt") & ", " & _
                                        " '','','', '" & dtDetail.Rows(intLoop).Item("UnitID") & "', '" & dtDetail.Rows(intLoop).Item("RefType") & "', " & _
                                        " " & dtDetail.Rows(intLoop).Item("recEnable") & ", " & _
                                        " " & dtDetail.Rows(intLoop).Item("recDirty") & ", " & _
                                        " '" & CommonFxn.User.ID & "', " & _
                                        "  getDate(), " & _
                                        " '" & CommonFxn.User.ID & "', " & _
                                        "  getDate())"

                            If CommonFxn.ExecuteQuery(strQry, strpRowID & "|" & strpNewRowID, "Item Detail", "VpoInvoicePODtl") < 0 Then
                                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                                ErrorCode2Msg("Could not Insert Item / Set details in Item Detail Table")
                                Return False
                            End If
                            ''******* End Insert item in Hdr Table *********'
                        End If
                        '' End If
                    Else
                        ''******* Update item in Hdr Table *********'
                        strpNewRowID = dtDetail.Rows(intLoop).Item("pRowid")
                        strQry = "Update VpoInvoicePODtl " & _
                                  " Set InvoiceHdrID = '" & strpRowID & "', " & _
                                  " PurchaseOrderNo ='" & dtDetail.Rows(intLoop).Item("PurchaseOrderNo") & "', " & _
                                  " OrderRefNo ='" & dtDetail.Rows(intLoop).Item("RefNo") & "', " & _
                                  " ItemDescr ='" & Replace(dtDetail.Rows(intLoop).Item("ItemDescr"), "'", "''") & "' , " & _
                                  " OrderQty = " & dtDetail.Rows(intLoop).Item("OrderQty") & ", " & _
                                  " ItemPrice = " & dtDetail.Rows(intLoop).Item("ItemPrice") & ", " & _
                                  " TotalAmt = " & dtDetail.Rows(intLoop).Item("TotalAmt") & ", " & _
                                  " RefType = '" & dtDetail.Rows(intLoop).Item("RefType") & "', " & _
                                  " UnitID = '" & dtDetail.Rows(intLoop).Item("UnitID") & "', " & _
                                  " recEnable = " & dtDetail.Rows(intLoop).Item("recEnable") & ", " & _
                                  " recDirty= " & dtDetail.Rows(intLoop).Item("recEnable") & ", " & _
                                  " recUser='" & CommonFxn.User.ID & "', " & _
                                  " recDt= getDate() " & _
                                  " Where pRowID = '" & strpNewRowID & "'"

                        If CommonFxn.ExecuteQuery(strQry, strpRowID & "|" & strpNewRowID, "Item Detail", "VpoInvoicePODtl") < 0 Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not update Item / Set details in Item Detail Table")
                            Return False
                        End If
                        ''******* End Update item in Hdr Table *********
                    End If
                End If
            Next '' main Loop
            Return True
            ''''''''''''''''''''''''End Save Item'''''''''''''''''''
        End Function

        '' Delete Record from table
        Public Function RemoveGenenralInvoice(ByVal strProwID As String) As String

            Dim ds As DataSet
            Dim intCanDelete As Int16
            intCanDelete = 0
            strQry = " Select Status from VpoInvoiceHdr where pRowID = '" & Trim(strProwID) & "'"
            ds = CommonFxn.GetData(strQry)

            If ds.Tables(0).Rows(0).Item(0) = "65" Then

                Return "The work has already Closed! Cannot delete General Invoice"

            Else

                intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

            End If

            ''---------------Delete General Invoice Payment------------------------''

            If intCanDelete >= 0 Then
                strQry = "Delete from VPOInvoiceTaxDtl where InvoiceHdrID= '" & Trim(strProwID) & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry, strProwID, "Deletion  of General Invoice Detail ", "General Invoice Details")
            End If
            ''---------------------------------------------------------------------''

            ''---------------Delete General Invoice Details------------------------''

            If intCanDelete >= 0 Then
                strQry = "Delete from VPOInvoicePODtl where InvoiceHdrID = '" & Trim(strProwID) & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry, strProwID, "Deletion  of Invoice Header ", "General Invoice Invoice Header")
            End If
            ''---------------------------------------------------------------------''

            ''---------------Delete General Invoice Header------------------------''

            If intCanDelete >= 0 Then
                strQry = "Delete from VpoInvoiceHdr where pRowID = '" & Trim(strProwID) & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry, strProwID, "Deletion  of Payment Detail ", "General Invoice Payment Details")
            End If
            ''---------------------------------------------------------------------''

            If intCanDelete < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Return "Could not Delete this Item"
            Else
                CommonFxn.ExecuteQuery("Commit Tran")
                Return ""
            End If
        End Function

        ''Update Status
        Private Function UpdateInvoiceStatus(ByVal strProwID As String, ByVal strStatus As String) As String

            strQry = " UPDATE VpoInvoiceHdr SET " & _
                " Status = '" & strStatus & "' " & _
                " WHERE pRowID = '" & Trim(strProwID) & "' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Invoice Status!!")
                Return "Could not Update Invoice Status!!"
            End If
            Return ""
        End Function

        ''Delete Item 
        Public Function RemoveGenenralitem(ByVal strProwID As String) As String

            Dim ds As DataSet
            Dim intCanDelete As Int16
            intCanDelete = 0

            ''---------------Delete General Invoice Details------------------------''
            intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
            If intCanDelete >= 0 Then
                strQry = "Delete from VPOInvoicePODtl where pRowid = '" & Trim(strProwID) & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry, strProwID, "Deletion  of Invoice Header ", "General Invoice Invoice Header")
            End If
            ''---------------------------------------------------------------------------------''
            If intCanDelete < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Return "Could not Delete some Item"
            Else
                CommonFxn.ExecuteQuery("Commit Tran")
                Return ""
            End If
        End Function

        ''Display Taxes Calculation
        Protected Sub DisplayHTMLTaxesCal(ByVal sSectionName As String)
            'Dim intShowNoShow As FrontCommon.FormContentShow
            'intShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)

            Response.Write("<table name='VPOInvoiceCalculation_TBL' id='VPOInvoiceCalculation_TBL' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' -- Item Header --------------------------------------
            Response.Write("<tr class='silver' height='22'>")

            Response.Write("<td colspan='2' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true) ' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImg" & sSectionName & "' id='exImg" & sSectionName & "' />")
            Response.Write("&nbsp;<a id='a" & sSectionName & "' name='a" & sSectionName & "' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true) '>")
            Response.Write("Invoice Calculation</a>")
            Response.Write("</td>")

            Response.Write("<td " _
                            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                            & " colspan='3' align='right' class='BorderTopSilver'>&nbsp;")

            Response.Write("</td>")

            Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")

            Response.Write("</tr>")

            Response.Write("<tr id='ex" & sSectionName & "' name='ex" & sSectionName & "' " _
                           & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("<td colspan='6' width='100%' valign='top' class='BorderBottomSilver BorderRightSilver' >")

            Response.Write("<table width='100%' border='0' cellspacing='0' cellpadding='0'><tr><td width='100%' align='center' valign='top'>")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            Response.Write("<tr height='22'>")

            Response.Write("<td colspan='2'>")

            Response.Write("&nbsp;<a id='txtCal' name='txtCal' class='questions Bold SmallCaps' >")
            Response.Write("Taxes Calculation</a>")
            Response.Write("</td>")


            Response.Write("<td id='ex" & sSectionName & "' name='ex" & sSectionName & "' colspan='2' align='right' class=''>&nbsp;")

            Response.Write("</td>")

            Response.Write("<td align='right' valign='top'>")

            Response.Write("<input type='hidden' name='hdID_" & sSectionName & "' id='hdID_" & sSectionName & "' />")
            Response.Write("<input type='hidden' name='hdTxt_" & sSectionName & "' id='hdTxt_" & sSectionName & "' />")
            Response.Write("<input type='hidden' name='hdSave_" & sSectionName & "' id='hdSave_" & sSectionName & "' />")

            Response.Write("<input type='button' name='btnSelected_" & sSectionName & "' id='btnSelected_" & sSectionName & "' " _
                              & " onclick='Section_HelpSelected(" & Chr(34) & sSectionName & Chr(34) & ")' style='width:0px;height:0px;visibility:hidden;' />")

            Response.Write("<img title='Add New' style='cursor: pointer' onclick='javascript:jsOpenHelp(" & Chr(34) & "1022" & Chr(34) & "," & Chr(34) & "hdTxt_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "hdID_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "btnSelected_" & sSectionName & "" & Chr(34) & ")' " _
                   & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                   & " alt='Select Taxes Type' name='imgHelp' />&nbsp;")


            Response.Write("<img title='Configuration' style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & "115" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                & " alt='Configure Taxes' name='imgHelp' />")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")

            Response.Write("</td>")

            Response.Write("</tr>")



            Response.Write("<tr id='ex" + sSectionName + "' name='ex" + sSectionName + "'  >")

            Response.Write("<td nowrap colspan = '6' align='left' valign='top'>")

            Response.Write("<table id='TBL_" + sSectionName + "' name='TBL_" + sSectionName + "' cellspacing='0' cellpadding='1' width='100%' border='0'></table> ")

            Response.Write("</td>")

            Response.Write("</tr>")

          
            Response.Write("</table>")
            Response.Write("<br>")

            Response.Write("</td></tr></table>")


            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr id='ex" & sSectionName & "' name='ex" & sSectionName & "' " _
                            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap colspan = '6' align='left' valign='top' class='BorderLeftSilver BorderRightSilver yellow Bold'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'><tr height='22px'>")
            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            'TotalValue = IIf(strVPOTypeID = "31", CalculateTotalAmount(), 0)
            Response.Write("&nbsp;Total Amount:<input id='txtTotalCost' name='txtTotalCost' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            Response.Write("&nbsp;Tax:<input id='txtVPOTotalTax' name='txtVPOTotalTax' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")


            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            Response.Write("&nbsp;Net Amount:<input id='txtValueTotalAmount' name='txtValueTotalAmount' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            'Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            'Response.Write("&nbsp;Advance:<input id='txtVPOAdvance' name='txtVPOAdvance' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            'Response.Write("</td>")

            'Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            'Response.Write("&nbsp;Due Amount:<input id='txtVPODueAmt' name='txtVPODueAmt' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            'Response.Write("</td>")
            Response.Write("</tr></table>")

            Response.Write("</td>")

            Response.Write("</tr>")


            Response.Write("<tr >")
            Response.Write("<td colspan='6' width='100%' class='BorderTopSilver'>")
            Response.Write("</td></tr>")

            Response.Write("</table>")
            Response.Write("<br>")
        End Sub

        ''Get TaX Calculation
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
                dr = dt_TaxCalculation.Select("pRowID = '" & sSubArr(1) & "'")
                If dr.Length < 1 Then
                    Ndr = dt_TaxCalculation.NewRow()
                    Ndr("pRowID") = "N_W" & A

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
            Return blnDirty
        End Function

        ''Save TaX Calculation
        Private Function Save_TaxCalculation(ByVal sInvoiceHdrID As String) As Boolean
            Dim i, IsSelected As Integer
            Dim strQry, str_RowID, str_RowType, str_TaxRowID As String

            For i = 0 To dt_TaxCalculation.Rows.Count - 1
                str_RowID = Trim(dt_TaxCalculation.Rows(i).Item("pRowID"))
                IsSelected = Val(dt_TaxCalculation.Rows(i).Item("recEnable"))
                If str_RowID.Length > 3 Then
                    str_RowType = str_RowID.Substring(0, 3)
                Else
                    str_RowType = "N_W"
                End If

                If str_RowType = "N_W" Then
                    If IsSelected < 1 Then Continue For
                    str_TaxRowID = CommonFxn.GenerateNewID("VPOInvoiceTaxDtl")
                    strQry = "Insert into VPOInvoiceTaxDtl (pRowID, LocID, InvoiceHdrID,TaxHeadID, SeqNo,TaxFormulaType,TaxFormulaValue,TaxCalculateValue, " & _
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
                    str_TaxRowID = Trim(dt_TaxCalculation.Rows(i).Item("PRowID"))
                    If IsSelected = 1 Then

                        If dt_TaxCalculation.Rows(i).Item("recDirty") < 1 Then Continue For

                        strQry = "Update VPOInvoiceTaxDtl Set " & _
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
                        strQry = "Delete From VPOInvoiceTaxCalculation  Where Isnull(InvoiceHdrID,'') = '" & sInvoiceHdrID & "' And pRowID ='" & Trim(str_TaxRowID) & "'  "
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

#Region "Common Function"
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

        ''For Validate Duplicate Invoice No
        Private Function ServerSideValidation(ByVal strProwID As String) As Boolean

            strQry = " Select pRowID From VpoInvoiceHdr " & _
                " Where InvoiceNo = '" & Replace(dtHdr.Rows(0).Item("InvoiceNo"), "'", "''") & "' " & _
                 "       And pRowID <> '" & strProwID & "' "

            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Duplicate Invoice No.")
                Return False
            End If
            Return True
        End Function

        ''Load Menu
        Private Sub BuildDocMenu()

            Dim c1MenuItem As New C1MenuItem


            mnuPOOptions.Items.Clear()

            ' --- Save PO --------------------------------------
            If btnSubmit.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")", "..\sysImages\icon_Save.gif")
                mnuPOOptions.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' --- Hold PO --------------------------------------
            If btnHold.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Hold", "javascript:ClickServerSizeButton(" & Chr(34) & btnHold.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(20))
                mnuPOOptions.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' --- Close PO -------------------------------------
            If btnClose.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(65))
                mnuPOOptions.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' --- Cancel PO ------------------------------------
            If btnCancel.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Cancel", "javascript:ClickServerSizeButton(" & Chr(34) & btnCancel.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(50))
                mnuPOOptions.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' --- Delete PO ------------------------------------
            If btnDelete.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.CrossRed))
                mnuPOOptions.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' --- Rework PO ------------------------------------
            If btnRework.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.UndoIcon))
                mnuPOOptions.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' --- Approve PO -----------------------------------
            If btnApprove.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Approve", "javascript:ClickServerSizeButton(" & Chr(34) & btnApprove.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(70, , True))
                mnuPOOptions.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------
            ''Print Menu

            c1MenuItem = FrontObject.CreateC1MenuItem(0, " Print", "javascript:PrintDocs('GENERALINVOICE','" & Trim(strpRowID) & "','GENERALINVOICE','1')", "..\sysImages\Print.jpg")
            mnuPOOptions.Items.Add(c1MenuItem)
            '' FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strpRowID), "GENERALINVOICE", "javascript:PrintDocs('GENERALINVOICE','" & Trim(strpRowID) & "','""',"")")

            ' ===================================================================================            

            mnuPOOptions.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub

#End Region

#Region "Save Data"

        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnHdrDirty As Boolean
            ''***********************************************For Save Data *******************************************''
            blnHdrDirty = GetGeneralHeader()
            GetGeneralItemDetail()


            ' -- Server Size Validation -----------------------------------------------
            If IsAutoInvoice Then
                If Not ServerSideValidation(strpRowID) Then
                    LoadDataTables()
                    Exit Sub
                End If
            End If

            ' -- Save Data ------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            If blnHdrDirty Then
                If Not SaveInvoiceHeader(strpRowID) Then '' Insert Data in Header Table
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update General Header!")
                    Exit Sub
                End If
            End If

            If intAutoInvoice < 1 Then
                CommonFxn.CodeGenerationLogic.GenerateNumber("70", strpRowID)
            End If

            If blnItemDirty Then
                If Not SaveInvoiceItem() Then '' Insert Data in Detail Table
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    LoadDataTables()    ''If Error Occured than Load Datatable
                    Exit Sub
                End If
            End If

            'Tax Calculation Insert Update------------
            If Get_TaxCalculation(strpRowID) Then
                If Not Save_TaxCalculation(strpRowID) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    LoadDataTables()
                End If
            End If
            'Tax Calculation Insert Update-------------

            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            LoadDataTables()
            blnRefresh = True
            ''********************************************************************************************************''
        End Sub

#End Region

#Region "Delete Data"

        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strTemp As String
            strTemp = RemoveGenenralInvoice(strpRowID)
            ErrorCode2Msg(strTemp)
            intCloseMe = IIf(Trim(strTemp) <> "", 0, 1)
        End Sub

        Protected Sub btnSetDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSetDelete.ServerClick
            Dim strTemp, arrCheck(), arrchk(), strprowID As String
            Dim i As Integer
            Dim blnError As Boolean
            strTemp = Request("chkRemove")
            If Trim(strTemp) = "" Then Exit Sub
            arrCheck = Split(strTemp, ",")
            For i = 0 To arrCheck.Length - 1

                strprowID = arrCheck(i)
                strTemp = RemoveGenenralitem(strprowID)
                ''strTemp = POFxn.RemoveSetItem(arrchk(0))
                If Not blnError Then blnError = Trim(strTemp) <> ""
                'strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                '    & IIf(Trim(strTemp) <> "", 0, 1) & "`" & arrchk(1)
            Next
            If blnError Then ErrorCode2Msg("Some of the item(s) could not be removed")
            LoadDataTables()
        End Sub

#End Region

#Region "Update Status"
        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnCancel.ServerClick, btnHold.ServerClick, btnRework.ServerClick, btnApprove.ServerClick
            Dim strErrMsg As String
            strErrMsg = UpdateInvoiceStatus(strpRowID, IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNCLOSE", "65", IIf(UCase(sender.id) = "BTNHOLD", "20", IIf(UCase(sender.id) = "BTNAPPROVE", "70", "00")))))

            If Trim(strErrMsg) <> "" Then
                ErrorCode2Msg(strErrMsg)
                Exit Sub
            End If

            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadDataTables()
            blnRefresh = True
        End Sub
#End Region

#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region " Client Side Script "

        Protected Function BuildClientSideScript_ItemDescription() As String

            Dim strSomeScript, strPurchaseorderNo, sItemdescr, strOrderef, strUnitID, StrUnitDescr As String
            strSomeScript = ""

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "ItemDescription_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------
            ' '' ---------- Add Items ------------------------------------------------------------------------
            Dim intLoopData As Integer

            For intLoopData = 0 To dtDetail.Rows.Count - 1

                strPurchaseorderNo = dtDetail.Rows(intLoopData).Item("PurchaseOrderNo")
                sItemdescr = dtDetail.Rows(intLoopData).Item("ItemDescr")
                strOrderef = dtDetail.Rows(intLoopData).Item("OrderRefNo")
                strUnitID = dtDetail.Rows(intLoopData).Item("UnitID")
                StrUnitDescr = dtDetail.Rows(intLoopData).Item("UnitDescr")

                strSomeScript &= "ItemDescription_addItem('" & Trim(dtDetail.Rows(intLoopData).Item("pRowID")) & "', " & _
                    " '" & Replace(Trim(strPurchaseorderNo), "'", "&#39;") & "', " & _
                    " '" & Trim(sItemdescr) & "', " & _
                    " '" & Trim(strOrderef) & "', " & _
                    " " & Trim(dtDetail.Rows(intLoopData).Item("OrderQty")) & ", " & _
                    " " & Trim(dtDetail.Rows(intLoopData).Item("ItemPrice")) & ", " & _
                    " " & Trim(dtDetail.Rows(intLoopData).Item("TotalAmt")) & ", " & _
                    " '" & Trim(dtDetail.Rows(intLoopData).Item("pRowID")) & "', " & _
                    " '" & Trim(strUnitID) & "', " & _
                    " '" & Trim(StrUnitDescr) & "', " & _
                    " '" & Trim(dtDetail.Rows(intLoopData).Item("RefNo")) & "', " & _
                    " '" & Trim(dtDetail.Rows(intLoopData).Item("RefType")) & "');" & vbNewLine
            Next
            ' '' ---------------------------------------------------------------------------------------------
            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ItemDescription_SetIndex(ItemDescription_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------
            Return strSomeScript

        End Function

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
               & " " & Val(dt_TaxCalculation.Rows(i).Item("recEnable")) & ", " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("pRowID")) & "', " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadID")) & "', " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadName")) & "', " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaType")) & ", " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaValue")) & ", " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxCalculateValue")) & " " _
               & " );" & vbNewLine
                Next
            End If

            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            'strSomeScript &= "Material_01_SetIndex(Material_01_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.GeneralInvoiceEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------
            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("InvoiceTaxCalculationJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/AddOns/InvoiceTaxCalculation.js")

            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('GeneralInvoiceEntry', GeneralInvoiceEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '' ----------------------------------------------------------------------
            ''Register Js for Add Item ---------------------------------------------'

            '' ------Product Offer Add Item  ''Added By Niraj 02-mar-2015 -----------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("AddGeneralItemJS", "AddOns/AddGeneralItem.js")
            sbScript.Append(BuildClientSideScript_ItemDescription()) '' For Item
            Page.ClientScript.RegisterClientScriptInclude("InvoiceTaxCalculation", "AddOns/InvoiceTaxCalculation.js")
            sbScript.Append(BuildClientSideScript_TaxCalcultion()) '' For Payment 
            '' ----------------------------------------------------------------------

            ''------------------------------------------------------------------------''


            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            If blnRefresh = True Then
                sbScript.Append(" SetParentAttributeByID('btnRefreshFromChild','','click',''); " & vbNewLine)
            End If

            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)


        End Sub

#End Region
    End Class

End Namespace
