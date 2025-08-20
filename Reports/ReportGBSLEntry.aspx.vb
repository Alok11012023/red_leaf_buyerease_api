Namespace BuyerEaseBH
    Partial Class ReportGBSLEntry
        Inherits System.Web.UI.Page
#Region " Init "

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds, dsTemp As DataSet
        Public dtHdr As DataTable

        Public strOptionID, strRptType, strpRowID, strReportName, strtext, strRedirectPath, strModule As String
        Public intDtFormat, intMode, intSuccess, intLoop, rowcount, i As Integer
#End Region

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

#Region " Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = IIf(Trim(Request("OptionID")) = "", "", Request("OptionID"))
            strRptType = Request("rptType")
            strpRowID = Trim(Request("pRowID"))
            strModule = Trim(Request("module"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            strReportName = ""

            If Trim(strModule) = "INV" Then
                Select Case strRptType
                    Case "INSPCERT0", "INSPCERT1", "INSPCERT2", "INSPCERT3"
                        strReportName = "Inspection Certificate"
                    Case "SHIPINV", "SHIPINV1"
                        strReportName = "Shipping Invoice"
                    Case "PACKLISTCARTON"
                        strReportName = "Packing List - Carton wise"
                    Case "PACKLISTCONS", "PACKLISTCONS1"
                        strReportName = "Packing List - Consolidated"
                    Case "CANINV"
                        strReportName = "Canada Custom Invoice"
                    Case "ADVCARGOINST", "ADVCARGOINST1"
                        strReportName = "Advance Cargo Instruction"
                    Case "SNGLENTRY", "SNGLENTRY1"
                        strReportName = "Single Country Declaration"
                    Case "CERTORIGIN"
                        strReportName = "Certificate Of Origin"
                    Case "SHIPINST"
                        strReportName = "Shipping Instruction"
                    Case "BILLEX"
                        strReportName = "Bill of Exchange"
                    Case "BANKCERT"
                        strReportName = "Bank Certificate of Export"
                    Case "SHIPBILL"
                        strReportName = "Shipping Bill"
                    Case "Sample_Invoice"
                        strReportName = "Sample Invoice"
                    Case "RDCHALLAN"
                        strReportName = "Road Challan"
                    Case "VENSTAT"
                        strReportName = "Vendor Statement"
                    Case "DECLRGSP"
                        strReportName = "Declaration of Eligibility"
                   
                End Select
                LoadInvoiceReportData()
            ElseIf Trim(strModule) = "PO" Then
                Select Case strRptType
                    Case "PISHEETGBSL"
                        strReportName = "Proforma Invoice (GBSL)"
                End Select
                LoadPOReportData()
            ElseIf Trim(strModule) = "POEXPO" Then
                LoadPOReportDataEXPO()
            ElseIf Trim(strModule) = "PI" Then
                LoadPIReportData()
            ElseIf Trim(strModule) = "INSP" Then    'By Ankit_24_May_2010
                LoadInspectionData()
            ElseIf Trim(strModule) = "SAMINV" Then    'By Ankit_24_May_2010
                LoadSampleInvoiceData()
            ElseIf Trim(strModule) = "POFFER" Then
                LoadProductOfferData()
            ElseIf Trim(strModule) = "VPO" Then     ' Call LoadVPOReportData function By Amit Tiwari On 22-Oct-2014
                LoadVPOReportData()
            ElseIf Trim(strModule) = "POMRP" Then     ' Call LoadPOMRPReportData function By Amit Tiwari On 20-Nov-2014
                LoadPOMRPReportData()
                strReportName = IIf(strRptType = "GeneralOrderTracking", "General Order Tracking", "PO MRP Printing") 'Added By DK(22May2015) Fro General Order Tracking
            ElseIf Trim(strModule) = "GENERALINVOICE" Then
                LoadGeneralInVoice()
            ElseIf Trim(strModule) = "VPOINVOICEPRINT" Then  ' Added By Amit Tiwari On 26-Mar-2015
                LoadVPOInvoice()
            ElseIf Trim(strModule) = "QR" Then
                ' Added By Amit Tiwari On 08-May-2015 For Divine Sourcing Fabric Inspection
                LoadFabricInspection()
            ElseIf Trim(strModule) = "ARTICLE39" Then
                LoadArticleIssue()
            ElseIf Trim(strModule) = "ENQ" Then 'Added by Niraj for 29-04-2016 
                LoadEnquiry()
            End If
            'Select Case strRptType
            '    Case "INSPCERT"
            '        strReportName = "Inspection Certificate"
            '        LoadDataINSPCERT()
            'End Select
            Me.Title = strReportName
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Protected Sub btnPrint_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPrint.ServerClick, btnPDF.ServerClick, btnMail.ServerClick
            Dim blnDirty, blnError As Boolean
            Dim intOpenMode As Integer
            blnError = True
            intOpenMode = 0
            ' -- Get Form Values ----------------------------------------
            Select Case strModule
                Case "INV"
                    blnDirty = GetInvoiceReportData()
                Case "PO"
                    blnDirty = GetPOReportData()
                Case "INSP"
                    blnDirty = GetInspectionData()
                Case "SAMINV"
                    blnDirty = GetSampleInvoiceData()
                Case "POFFER"
                    blnDirty = GetProductOfferData()
            End Select
            ' -----------------------------------------------------------

            ' -- Save Data ----------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Exit Sub
            Select Case strModule
                Case "INV"
                    If blnDirty Then blnError = SaveShippingReportData()
                Case "PO"
                    If blnDirty Then blnError = SavePOReportData()
                Case "INSP"
                    If blnDirty Then blnError = SaveInspectionData()
                    strpRowID = Trim(strpRowID) & "|" & Trim(ds.Tables(0).Rows(0).Item("DefectListType")) '' & "|" & Trim(strRptType)
                Case "SAMINV"
                    If blnDirty Then blnError = SaveSampleInvoiceData()
                Case "POFFER"
                    If blnDirty Then blnError = SaveProductOfferData()
            End Select
            If Not blnError Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
            ' -----------------------------------------------------------
            If UCase(sender.id) = "BTNPDF" Then
                intOpenMode = 1
            ElseIf UCase(sender.id) = "BTNMAIL" Then
                intOpenMode = 2
            End If

            intSuccess = 7
            If intSuccess = 7 And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                strRedirectPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                    & "/Reports/ReportViewer.aspx?OptionID=" & Trim(strOptionID) _
                    & "&rptType=" & Trim(strRptType) _
                    & "&OpenMode=" & intOpenMode _
                    & "&ParamInfo=" & Trim(strpRowID) & ""

                If Trim(strRptType) = "PISheet_Entry" Then
                    'Date|PO|Order No|Division|Buyer
                    strRedirectPath &= "&MoreCriteria=" & Val(Request("cboDateType")) & "|" & _
                                    IIf(Request("chkPO") = "on", 1, 0) & "|" & IIf(Request("chkOrder") = "on", 1, 0) & "|" & _
                                    IIf(Request("chkDivision") = "on", 1, 0) & "|" & IIf(Request("chkBuyer") = "on", 1, 0)
                ElseIf Trim(strRptType) = "CERTORIGIN" Then
                    strRedirectPath &= "&MoreCriteria=" & Val(Request("cboFormType"))
                End If

                Response.Redirect(strRedirectPath, True)
            End If
        End Sub
#End Region

#Region " Shipping Related "
        Private Sub LoadInvoiceReportData()
            Dim strQry As String
            ' -- Load Invoice Header -----------------------------------------------
            strQry = "Select Inv.pRowID, Inv.InvNo, Inv.InvDt, Inv.Status,ISNULL(Inv.POType,0) as POType," & _
                " ISNULL(Inv.VendorID,'') As VendorID,ISNULL(Inv.CompanyID,'') As CompanyID,ISNULL(Inv.CustomerID,'') As CustomerID," & _
                " VendorName = (Case ISNULL(gdVendor.Name,'') When '' Then ISNULL(gdVendor.DisplayName,'') Else ISNULL(gdVendor.Name,'') End), " & _
                " CompanyName = (Case ISNULL(gdCompany.Name,'') When '' Then ISNULL(gdCompany.DisplayName,'') Else ISNULL(gdCompany.Name,'') End), " & _
                " CustomerName = (Case ISNULL(gdCustomer.Name,'') When '' Then ISNULL(gdCustomer.DisplayName,'') Else ISNULL(gdCustomer.Name,'') End), " & _
                " ISNULL(Inv.LRID, '') As LRID, ISNULL(gdCustomer.ICFormat,0) As ICFormat, ISNULL(gdCustomer.ICNumber,0) As ICNumber, " & _
                " /* ------ Values ---------------------------*/ " & _
                " ISNULL(Inv.CurrencyID , '') As CurrencyID,Inv.vInvoiceValue As InvoiceValue, " & _
                " Case GenCurr.Abbrv  When '' Then GenCurr.MainDescr " & _
                "                    Else GenCurr.Abbrv End As Currency, " & _
                "/* ------ Misc -----------------------------*/  " & _
                " ISNULL(LogUM.UserName,'') As LoginUserName,ISNULL(LogUM.Desg,'') As Designation," & _
                " ISNULL(Tbl.TeamDescr,'') As LRName," & _
                " /*IC Specification*/ " & _
                " Inv.ICDate,ISNULL(ICText,'') As ICText,inv.ICInspectionDate , ISNULL(ICName,'') As ICName," & _
                " ISNULL(Inv.ICSign1,'') As ICSign1, ISNULL(Inv.ICSign2,'') As ICSign2, " & _
                " ISNULL(Inv.ICDateCaption,'') As ICDateCaption, ISNULL(Inv.ICInspDateCaption,'') As ICInspDateCaption, " & _
                " ISNULL(Inv.ICStationary, 0) As ICStationary, " & _
                " ISNULL(ICDesignation,'') As ICDesignation,'' as PONo,ISNULL(ICApprovedBy,'') as ICApprovedBy, " & _
                " ISNULL(ICApprovedByDesignation,'') As ICApprovedByDesignation, Inv.ShowSetDetails, " & _
                "/*General*/ " & _
                " Inv.NotApplicable,Inv.BillType,Inv.BillNumber,Inv.BillDate, Inv.ItemDesc, Inv.PrintRemarks, " & _
                " ISNULL(Inv.Notify1, '') as Notify1, ISNULL(Inv.Notify2, '') as Notify2,ISNULL(Inv.ToPayDescr,'') as ToPayDescr, " & _
                " ISNULL(Inv.ConsigneedTo,0) As ConsigneedTo,Inv.Detail,ISNULL(Inv.ShowItemDim,0) As ShowItemDim,  " & _
                " ISNULL(Inv.ShowBarCode,0) As ShowBarCode,  " & _
                " ISNULL(Inv.OrderNo,'') As OrderNo,ISNULL(DeliveryAddress,'') as DeliveryAddress, " & _
                " ChKPhoneFax as IncludePhoneFax, ChKBankDetail as IncludeBankDetail," & _
                " AddtionalDiscountPrintingEffect As DiscountEffect ,AddtionalDiscountPrintingCaption as DiscountCaption,AddtionalDiscountPrintingValue as DiscountAmount, " & _
                " ISNULL(ForwarderID,'') As ForwarderID, " & _
                " " & _
                " Inv.PrePrinted, ISNULL(Inv.GSPItemType,'') As GSPItemType, " & _
                " ISNULL(Inv.MeansOfTransport, '') As MeansOfTransport, Inv.SignatoryDate, " & _
                " ISNULL(Inv.ReferenceNo, '') As ReferenceNo, ISNULL(Inv.RefPrefix, '') As RefPrefix, " & _
                " ISNULL(Inv.BookNo, '') As BookNo," & _
                " " & _
                " Inv.ChallanNo, Inv.ChallanDt, " & _
                " TransportName = ISNULL(Inv.TransportName, (SELECT TOP 1 ISNULL(TransportName,'') FROM InvoiceHdr ORDER BY ChallanPrintDt DESC )), " & _
                " ISNULL(Inv.GRRRNo,'') As GRRRNo, Inv.GRRRDate, ISNULL(Inv.TruckNo,'') As TruckNo, ISNULL(Inv.DeliveryAt,'') As DeliveryAt " & _
                " " & _
                " From InvoiceHdr Inv  " & _
                " Left Join AssoHeader gdVendor on gdVendor.pRowID = Inv.VendorID  " & _
                " Left Join AssoHeader gdCompany on gdCompany.pRowID = Inv.CompanyID  " & _
                " Left Join AssoHeader gdCustomer on gdCustomer.pRowID = Inv.CustomerID  " & _
                " Left Join UserMaster LogUM On LogUM.pUserID ='" & Trim(CommonFxn.User.ID) & "' " & _
                " Left Join GenMst GenCurr on GenCurr.pGenRowID=Inv.CurrencyID and GenCurr.GenID = '180' And GenCurr.recEnable = 1  " & _
                " Left Join (Select sh.pRowID As TeamID, sh.UserName As TeamDescr  " & _
                "           From SubTeamHeader sh  " & _
                "           Where sh.UserType in ('02')) As Tbl " & _
                "  on Tbl.TeamID=inv.LRID " & _
                " Where Inv.pRowID = '" & Trim(strpRowID) & "'"

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            ' --------To Build Product And Composition String---------------------
            If dtHdr.Rows(0).Item("ItemDesc") = "" Then
                Dim strValue, StrProduct, strComposition As String
                strValue = "" : StrProduct = "" : strComposition = ""

                strQry = " Select  Distinct ISNULL(GenComp.MainDescr,'') As CompDescr,ISNULL(gdProduct.MainDescr,'') As ProductName " & _
                    " From InvoicePODtl InvItem   " & _
                    " Inner Join POItemHdr BOSet On BOSet.pRowID = InvItem.POItemHdrID    " & _
                    " Inner Join POItemDtl Dtl On Dtl.POItemHdrID = BOSet.pRowID   " & _
                    " Inner Join ItemMst Itm On Itm.pRowID = Dtl.ItemID   " & _
                    " Inner Join gdProduct gdProduct On gdProduct.pGenRowID = Itm.ProdID      " & _
                    " Left outer join GenMst GenComp On GenComp.pGenRowID = Itm.ComposID   " & _
                    " Where InvItem.InvHdrID ='" & Trim(strpRowID) & "'"
                dsTemp = CommonFxn.GetData(strQry)

                ' ---------------------------------------------------------------------

                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    ' --- Build Product String ---------------------------------------
                    strValue = "|" & Trim(dsTemp.Tables(0).Rows(i).Item("ProductName")) & "|"
                    If Trim(dsTemp.Tables(0).Rows(i).Item("ProductName")) <> "" And InStr(StrProduct, strValue) < 1 Then
                        StrProduct &= IIf(StrProduct <> "", ", ", "") & strValue
                    End If
                    ' -----------------------------------------------------------------
                    ' --- Build Composition String ---------------------------------------
                    strValue = "|" & Trim(dsTemp.Tables(0).Rows(i).Item("CompDescr")) & "|"
                    If Trim(dsTemp.Tables(0).Rows(i).Item("CompDescr")) <> "" And InStr(strComposition, strValue) < 1 Then
                        strComposition &= IIf(strComposition <> "", ", ", "") & strValue
                    End If
                    ' -----------------------------------------------------------------
                Next
                dtHdr.Rows(0).Item("ItemDesc") = Trim(IIf(StrProduct <> "", Replace(StrProduct, "|", "") & Chr(13) & Replace(strComposition, "|", ""), Replace(strComposition, "|", "")))
            End If

        End Sub
        ' Load General Invoice Data Added By Niraj 26 Mar 2015
        Private Sub LoadGeneralInVoice()
            Dim strQry As String

            ' -- Load Header -----------------------------------------------
            strQry = " Select ISNULL(InvHdr.pRowID, '') As pRowID, ISNULL(InvHdr.InvoiceNo,'') As InvoiceNo, ISNULL(InvHdr.InvoiceDate,'') As InvoiceDate," & _
                     " ISNULL(InvHdr.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') As CompanyName,  ISNULL(InvHdr.invoiceDescription,'') As invoiceDescription, " & _
                     " ISNULL(InvHdr.tempInvoiceNo,'') As tempInvoiceNo, ISNULL(InvHdr.VendorInvoiceNo,'') As VendorInvoiceNo,   ISNULL(InvHdr.TaxAmount,0) As TaxAmount, " & _
                     " ISNULL(InvHdr.Remarks,'') As Remarks, ISNULL(InvHdr.Status, '') As Status From VpoInvoiceHdr " & _
                     " InvHdr Left Join AssoHeader Co On Co.pRowID=InvHdr.CompanyID " & _
                     " Where InvHdr.pRowID = '" & Trim(strpRowID) & "' And InvHdr.AssoType='0' "
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

        End Sub
        ' Load VPO Invoice Data Added By Amit Tiwari On 26-Mar-2015
        Private Sub LoadVPOInvoice()
            Dim strQry As String
            ' -- Load Header -----------------------------------------------
            strQry = " Select ISNULL(InvHdr.pRowID, '') As pRowID, ISNULL(InvHdr.InvoiceNo,'') As InvoiceNo, ISNULL(InvHdr.InvoiceDate,'') As InvoiceDate," & _
                     " ISNULL(InvHdr.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') As CompanyName, ISNULL(InvHdr.VendorID,'') As VendorID, ISNULL(v.DisplayName,'') As Party, " & _
                     " ISNULL(InvHdr.tempInvoiceNo,'') As tempInvoiceNo, ISNULL(InvHdr.VendorInvoiceNo,'') As VendorInvoiceNo,   ISNULL(InvHdr.TaxAmount,0) As TaxAmount, " & _
                     " ISNULL(InvHdr.Remarks,'') As Remarks, ISNULL(InvHdr.Status, '') As Status From VPOInvoiceHdr " & _
                     " InvHdr Left Join AssoHeader Co On Co.pRowID=InvHdr.CompanyID " & _
                     " Left JOIN AssoHeader v on v.pRowID = InvHdr.VendorID " & _
                     " Where InvHdr.pRowID = '" & Trim(strpRowID) & "' And InvHdr.OrderType <> '' "
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
        End Sub
        ' Load FabricInspection Header Data Added By Amit Tiwari On 08-May-2015
        Private Sub LoadFabricInspection()
            Dim strQry As String
            strQry = ""
            ' -- Load Header -----------------------------------------------
            strQry &= "SELECT QRItemHdr.pRowID As QRPOItemHdrID, QRHdr.ActivityID, QRHdr.InspectionDt, ISNULL(Cust.DisplayName,'') as Customer,  " & _
                " POItemDtl.ItemID, DtlItm.ItemDescr, ISNULL(DtlItm.IntroCode,'') As ItemNo, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, " & _
                " ISNULL(QRItemMM.ItemDescr, '') As QRItemBaseMaterialDs, " & _
                " ISNULL(QRItem.BaseMaterial_AddOnInfo, '') As QRItemBaseMaterial_AddOnInfo, " & _
                " VendorName = (Case ISNULL(gdVendor.Name,'') When '' Then ISNULL(gdVendor.DisplayName,'') Else ISNULL(gdVendor.Name,'') End), " & _
                " ISNULL(POTnA.ReqdQty, 0) As ReqdQty, QRItem.InspectedQty, QRItem.AcceptedQty, ISNULL(shQR.UserName,'') As QR, " & _
                " (Case When QRHdr.InspectionResult = 0 Then 'Accepted' When QRHdr.InspectionResult = 1 Then 'Not Accepted' When QRHdr.InspectionResult = 2 Then 'Hold' End) As InspectionResult " & _
                " FROM QRPOItemDtl QRItem  " & _
                " INNER JOIN QRPOItemHdr QRItemHdr on QRItemHdr.pRowID = QRItem.QRPOItemHdrID  " & _
                " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemHdr.QRHdrID " & _
                " LEFT JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " LEFT JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
                " LEFT JOIN ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID " & _
                " LEFT JOIN vwMaterialMst QRItemMM On QRItemMM.pRowID = QRItemHdr.BaseMaterialID " & _
                " LEFT JOIN POTnA On POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                "                   AND POTnA.ActivityID = QRHdr.ActivityID " & _
                "                   AND POTnA.MaterialID = QRItemHdr.BaseMaterialID " & _
                " LEFT JOIN gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID  " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010'  " & _
                " INNER JOIN AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID  " & _
                " INNER JOIN AssoHeader gdVendor On gdVendor.pRowID = QRHdr.VendorID  " & _
                " LEFT JOIN AssoAddress gdVendorAddr on gdVendorAddr.AddrType = '01' And gdVendorAddr.AssoID = gdVendor.pRowID  " & _
                " LEFT JOIN AssoAddress gdFactoryAddr on gdFactoryAddr.AssoID = QRHdr.VendorID AND gdFactoryAddr.pRowID = QRHdr.VendorAddress  " & _
                " LEFT JOIN AssoHeader gdCompany on gdCompany.pRowID = QRHdr.CompanyID AND gdCompany.AssociatetypeID='91'  " & _
                " LEFT JOIN SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID  " & _
                " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " LEFT JOIN sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status)  " & _
                " WHERE QRItem.QRHdrID =  '" & Trim(strpRowID) & "'" & _
                " ORDER BY QRItem.QRPOItemHdrID, QRItem.pRowID "
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
        End Sub
#Region "Display Data"
        Public Sub DisplayShippingReportData()
            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Invoice No., Invoice Date -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Invoice No.&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("InvNo")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight  BorderTop BorderBottom Questions'>&nbsp;Invoice Date&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvDT"), 0) & "</td>")
            Response.Write("</tr>")

            ' ---- Vendor, Customer -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("POType")) < 20, "Vendor", "Exporter") & "</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("POType")) < 20, Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;"), Replace(dtHdr.Rows(0).Item("CompanyName"), "'", "&#39;")) & "</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'>&nbsp;" & Replace(dtHdr.Rows(0).Item("CustomerName"), "'", "&#39;") & "</td>")
            Response.Write("</tr>")

            Select Case strRptType
                Case "INSPCERT0", "INSPCERT1", "INSPCERT2", "INSPCERT3"
                    DisplayInspectionCertificate()
                Case "SHIPINV", "SHIPINV1", "PACKLISTCARTON", "PACKLISTCONS", "PACKLISTCONS1"
                    displayInvoice()
                Case "CANINV", "ADVCARGOINST", "ADVCARGOINST1", "SNGLENTRY", "SNGLENTRY1", "SHIPINST", "CERTORIGIN", "VENSTAT", "DECLRGSP"
                    DisplayExport()
                Case "BILLEX"
                    displayBillOfExchange()
                Case "RDCHALLAN"
                    displayRoadChallan()
            End Select

            Response.Write("</table>")


        End Sub
        Public Sub DisplayInspectionCertificate()

            ' ---- LR, IC Date ----------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;LR Name&nbsp;</td>")
            Response.Write("<td  style='width:40%'class='BorderRight BorderBottom Questions'>" & Replace(Trim(dtHdr.Rows(0).Item("LRName")), "'", "&#39;") & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Questions Bold'>&nbsp;")
            Response.Write("<input type='text' id='txtICDateCaption' name='txtICDateCaption' maxLength='50' value='" & IIf(Trim(dtHdr.Rows(0).Item("ICDateCaption")) = "", "IC Date", Trim(dtHdr.Rows(0).Item("ICDateCaption"))) & "' class='InputNoBorder Bold NinePX' style='width:90%' >")
            Response.Write("&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtDate", "hdDate", CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtHdr.Rows(0).Item("ICDate")), Now(), dtHdr.Rows(0).Item("ICDate"))), , Trim(strpRowID) <> "", True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ---- Name, Designation ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Bold'>&nbsp;Name&nbsp;</td>")
            Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>")
            Response.Write("<input type='text' name='txtName' id='txtName' maxlength='50'class='InputNoBorder' style='width:80%' value='" & IIf(dtHdr.Rows(0).Item("ICName") = "", Replace(dtHdr.Rows(0).Item("LoginUserName"), "'", "&#39;"), Replace(dtHdr.Rows(0).Item("ICName"), "'", "&#39;")) & "'/>")
            Response.Write("</td>")

            Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Designation&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
            Response.Write("<input type='text' name='txtDesignation' id='txtDesignation' maxlength='50' class='InputNoBorder' style='width:80%' value='" & IIf(dtHdr.Rows(0).Item("ICDesignation") = "", Replace(dtHdr.Rows(0).Item("Designation"), "'", "&#39;"), Replace(dtHdr.Rows(0).Item("ICDesignation"), "'", "&#39;")) & "'/>")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ---- Approved By, Designation ---------------------------------------
            If Val(dtHdr.Rows(0).Item("ICFormat")) <> 2 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Bold'>&nbsp;Approved By&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>")
                Response.Write("<input type='text' name='txtICApprovedBy' id='txtICApprovedBy' maxlength='50'class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("ICApprovedBy"), "'", "&#39;") & "'/>")
                Response.Write("</td>")

                Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Designation&nbsp;</td>")
                Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<input type='text' name='txtICApprovedByDesignation' id='txtICApprovedByDesignation' maxlength='50' class='InputNoBorder' style='width:80%' value='" & IIf(dtHdr.Rows(0).Item("ICApprovedByDesignation") = "", "Accounts Executive", Replace(dtHdr.Rows(0).Item("ICApprovedByDesignation"), "'", "&#39;")) & "'/>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            ' ---- IC Inspection Date ---------------------------------------------
            If True Then ' Val(dtHdr.Rows(0).Item("ICFormat")) = 2 Or Val(dtHdr.Rows(0).Item("ICFormat")) = 3 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Bold'>&nbsp;")
                Response.Write("<input type='text' id='txtICInspDateCaption' name='txtICInspDateCaption' maxLength='50' value='" & IIf(Trim(dtHdr.Rows(0).Item("ICInspDateCaption")) = "", "Inspection Date", Trim(dtHdr.Rows(0).Item("ICInspDateCaption"))) & "' class='InputNoBorder Bold NinePX' style='width:90%' >")
                Response.Write("&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtInspectionDate", "hdInspectionDate", _
                    CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ICInspectionDate")), _
                    0, Trim(strpRowID) <> "", , , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write("</td>")
                If Trim(strRptType) = "INSPCERT2" Then
                    Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Forwarder&nbsp;</td>")
                    Response.Write("<td nowrap style='width:40%' class='BorderRight BorderBottom'>")
                    '---------Query to get All Forwarder Address--------------------'
                    Dim strQry As String
                    Dim i As Integer
                    Dim dsTemp As DataSet
                    strQry = "" : dsTemp = Nothing

                    strQry = " Select pRowID, DisplayName " & _
                        " From AssoAddress where AssoMainID = '01' And AssoID  = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                        "  And AddrType='42' " & _
                        "       UNION        " & _
                        " Select '' As pRowID, '[Not Selected]' As DisplayName "
                    dsTemp = CommonFxn.GetData(strQry)

                    '---------------------------------------------------------------
                    Response.Write("<select id='cboForwarder' name='cboForwarder'  style='Font-Size:x-small; Width:140px'>")
                    For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                        Response.Write("<option value='" & Trim(dsTemp.Tables(0).Rows(i).Item("pRowID")) & "' " & IIf(dtHdr.Rows(0).Item("ForwarderID") = Trim(dsTemp.Tables(0).Rows(i).Item("pRowID")), "selected", "") & ">" & Trim(dsTemp.Tables(0).Rows(i).Item("DisplayName")) & "</option>")
                    Next
                    Response.Write("</select>&nbsp;&nbsp;&nbsp;")
                Else
                    Response.Write("<td nowrap style='width:10%' colspan='2' class='BorderRight BorderBottom Bold'>&nbsp;</td>")
                End If

                Response.Write("</tr>")
            End If

            ' ==== IC Signatory =================================================== 

            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='4' style='width:100%' class='BorderRight BorderLeft BorderBottom Bold'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:5%' class='BorderRight BorderLeft Bold'>&nbsp;Signatory&nbsp;</td>")
            Response.Write("<td nowrap style='width:5%' align='right' class='BorderRight Bold'>&nbsp;#1&nbsp;</td>")
            Response.Write("<td nowrap style='width:40%' class='BorderRight'>")
            Response.Write(FrontObject.FillHTMLComboGenDef("cboICSign1", "076", Trim(dtHdr.Rows(0).Item("ICSign1")), True, , , , "[none]"))
            Response.Write("</td>")
            If Trim(strRptType) = "INSPCERT0" Then
                Response.Write("<td nowrap style='width:10%' align='right' class='BorderRight Bold'>&nbsp;#2&nbsp;</td>")
                Response.Write("<td nowrap style='width:40%' class='BorderRight'>")
                Response.Write(FrontObject.FillHTMLComboGenDef("cboICSign2", "076", Trim(dtHdr.Rows(0).Item("ICSign2")), True, , , , "[none]"))
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ==== End - IC Signatory ===============================================

            ' ==== IC Stationary ================================================== 
            If Trim(strRptType) = "INSPCERT0" Then
                Response.Write("<tr>")
                Response.Write("<td nowrap colspan='4' style='width:100%' class='BorderRight BorderLeft BorderBottom Bold'>")
                Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%' class='BorderRight BorderLeft Bold'>&nbsp;Stationary&nbsp;</td>")
                Response.Write("<td nowrap style='width:90%' class='BorderRight Bold'>")
                Response.Write("&nbsp;<select id='cboICStationary' name='cboICStationary' style='Font-Size:x-small; Width:140px'>")
                Response.Write("<option value='0' " & IIf(dtHdr.Rows(0).Item("ICStationary") = "0", "selected", "") & ">Blank Stationary</option>")
                Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("ICStationary") = "1", "selected", "") & ">Letter Head</option>")
                Response.Write("<option value='2' " & IIf(dtHdr.Rows(0).Item("ICStationary") = "2", "selected", "") & ">Continuation Sheet</option>")
                Response.Write("</select>&nbsp;&nbsp;&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' ==== End - IC Stationary ==============================================

            '-----------Discount Caption and its effect in case of Vogue serv IC---------------
            If Trim(strRptType) = "INSPCERT2" Then
                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Bold'>&nbsp;Additional Discount&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>")
                Response.Write("&nbsp;<select id='CBODiscountEffect' name='CBODiscountEffect'  onChange='javascript:SetInspectionDetails()' style='Font-Size:x-small; Width:140px'>")
                Response.Write("<option value='0' " & IIf(dtHdr.Rows(0).Item("DiscountEffect") = "0", "selected", "") & ">Not Applicable</option>")
                Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("DiscountEffect") = "1", "selected", "") & ">Addition</option>")
                Response.Write("<option value='2' " & IIf(dtHdr.Rows(0).Item("DiscountEffect") = "2", "selected", "") & ">Deduction</option>")
                Response.Write("</select>&nbsp;&nbsp;&nbsp;")
                Response.Write("<input type='text' name='txtDiscountAmount' id='txtDiscountAmount' class='InputBorder questext2'  style='text-align:right;Width: 90px' value='" & Val(dtHdr.Rows(0).Item("DiscountAmount")) & "' onblur='checkNumeric(this,1)' maxlength='8' />")
                Response.Write("</td>")
                Response.Write("<td  id='tdCaption' name='tdCaption' nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;")
                Response.Write("<input type='text'  readonly name='txtCaption' id='txtCaption' class='InputNoBorder Bold'  value='Discount Text' />")
                Response.Write("</td>")
                Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<input type='text' name='txtDiscountCaption' id='txtDiscountCaption' maxlength='150' class='InputNoBorder' style='width:80%' value='" & IIf(dtHdr.Rows(0).Item("DiscountCaption") = "", Replace(dtHdr.Rows(0).Item("DiscountCaption"), "'", "&#39;"), Replace(dtHdr.Rows(0).Item("DiscountCaption"), "'", "&#39;")) & "'/>")
                Response.Write("</td>")
                Response.Write("</tr>")
                '--------Include Delivery Address -----------------------------------------------------------
                Response.Write("<tr><td colspan='4' class='FourPX '>&nbsp;</td></tr>")
                Response.Write("<tr class='silver' height='22'>")
                Response.Write("<td nowrap align='left' colspan='4' class='Questions Bold SmallCaps'>&nbsp;Delivery Address</td>")
                Response.Write("</tr>")
                Response.Write("<tr>")
                Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<textarea name='txtDeliveryAddress' id='txtDeliveryAddress' onblur='javascript:CheckTextAreaLength(this,200)' class='InputNoBorder'  style = 'width:100%' rows='3' cols='80'>")
                Response.Write("" & Replace(Trim(dtHdr.Rows(0).Item("DeliveryAddress")), "'", "&#39;") & " ")
                Response.Write("</textarea>")
                Response.Write("</td>")
                Response.Write("</tr>")
                '--------------------------------------------------------------------------------------------
            End If

            ' ---- Space and ICText ----------------------------------------------
            Response.Write("<tr><td colspan='4' class='FourPX '>&nbsp;</td></tr>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td nowrap align='left' colspan='4' class='Questions Bold SmallCaps'>&nbsp;Inspection Certificate Text</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='4' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
            Response.Write("<textarea id='txtICText' name='txtICText'  rows='10' class='inputNoBorder Questions' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' " & ">" & IIf(dtHdr.Rows(0).Item("ICText") = "", strtext, Replace(dtHdr.Rows(0).Item("ICText"), "'", "&#039;")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ---- Space and Remarks ----------------------------------------------
            Response.Write("<tr><td colspan='6' class='FourPX '>&nbsp;</td></tr>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td nowrap align='left' colspan='4' class='Questions Bold SmallCaps'>&nbsp;Remarks</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='4' class='BorderLeft BorderRight BorderBottom' width='100%' valign='Top'>")
            Response.Write("<textarea id='txtPrintRemarks' name='txtPrintRemarks'  rows='10' class='inputNoBorder Questions' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' " & ">" & Replace(dtHdr.Rows(0).Item("PrintRemarks"), "'", "&#039;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")

        End Sub
        Public Sub displayInvoice()
            '-----------Item Dimension And Bar Code For Multitech--------------------------------------------
            If CommonFxn.GetValidationValue(79) > 0 AndAlso strRptType <> "PACKLISTCONS1" Then
                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;Show Item Dimension&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>")
                Response.Write("&nbsp;<input type='checkbox' id='chkItemDim' name='chkItemDim'" & IIf(Val(dtHdr.Rows(0).Item("ShowItemDim")) = 1, "checked", "") & "/>")
                Response.Write("</td>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight  BorderBottom Questions Bold'>&nbsp;Show Barcode&nbsp;</td>")
                Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("&nbsp;<input type='checkbox' id='chkBarcode' name='chkBarcode'" & IIf(Val(dtHdr.Rows(0).Item("ShowBarCode")) = 1, "checked", "") & "/>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            '------------------------------------------------------------------------------------------------

            '--------Show Set Detail and Order No -----------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;Show Set Details&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderBottom Questions'>")
            Response.Write("&nbsp;<input type='checkbox' id='chkPO' name='chkPO'" & IIf(Val(dtHdr.Rows(0).Item("ShowSetDetails")) = 1, "checked", "") & "/>")
            Response.Write("</td>")

            '--------Include Designation ----------------------------------------------------------------
            If strRptType = "PACKLISTCONS1" OrElse strRptType = "SHIPINV1" Then
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;Designation&nbsp;</td>")
                Response.Write("<td style='width:40%' class='BorderRight BorderBottom Questions' >")
                Response.Write("<input type='text' name='txtICApprovedByDesignation' id='txtICApprovedByDesignation' maxlength='50' class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("ICApprovedByDesignation"), "'", "&#39;") & "'/>")
                Response.Write("</td>")
            Else
                '--------------------------------------------------------------------------------------------
                Response.Write("<td nowrap style='width:10%'class='BorderRight  BorderBottom Questions Bold'>&nbsp;Order No.&nbsp;</td>")
                Response.Write("<td align='left' style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<input type='text' name='txtOrderNo' id='txtOrderNo' maxlength='50' class='InputNoBorder' value='" & Trim(Replace(dtHdr.Rows(0).Item("OrderNo"), "'", "&#39;")) & "'/>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '-----------------------------------------------------------------------------------------------
            '--------Include Phone and To Pay -----------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;Include Phone and Fax&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderBottom Questions'>")
            Response.Write("&nbsp;<input type='checkbox' id='chkPhoneFax' name='chkPhoneFax'" & IIf(Val(dtHdr.Rows(0).Item("IncludePhoneFax")) = 1, "checked", "") & "/>")
            Response.Write("</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderRight BorderLeft BorderBottom Questions Bold'>")
            Response.Write("&nbsp;To Pay")
            Response.Write("</td >")
            Response.Write("<td nowrap style='width:40%' class='BorderRight BorderBottom'>")
            Response.Write("<input name='txtToPayDescr' id='txtToPayDescr' maxlength = '50' class='InputNoBorder ' value='" & Replace(Trim(dtHdr.Rows(0).Item("ToPayDescr")), "'", "&#39;") & "'>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '--------------------------------------------------------------------------------------------

            If strRptType = "SHIPINV1" Then
                '--------Include Bank Address----------------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;Include Bank Detail&nbsp;</td>")
                Response.Write("<td style='width:40%' class='BorderRight BorderBottom Questions' Colspan='3'>")
                Response.Write("&nbsp;<input type='checkbox' id='chkBankAddress' name='chkBankAddress'" & IIf(Val(dtHdr.Rows(0).Item("IncludeBankDetail")) = 1, "checked", "") & "/>")
                Response.Write("</td>")
                Response.Write("</tr>")
                '--------------------------------------------------------------------------------------------
            End If

            '--------Include Delivery Address -----------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='4' class='GroupHead'>&nbsp;Other Address&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
            Response.Write("<textarea name='txtDeliveryAddress' id='txtDeliveryAddress' onblur='javascript:CheckTextAreaLength(this,200)' class='InputNoBorder'  style = 'width:100%' rows='3' cols='80'>")
            Response.Write("" & Replace(Trim(dtHdr.Rows(0).Item("DeliveryAddress")), "'", "&#39;") & " ")
            Response.Write("</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '--------------------------------------------------------------------------------------------
            '--------Include ItemDesc--------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='4' class='GroupHead'>&nbsp;Item Description&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
            Response.Write("<textarea name='txtItemDesc' id='txtItemDesc' onblur='javascript:CheckTextAreaLength(this,200)' class='InputNoBorder'  style = 'width:100%' rows='3' cols='80'>")
            Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("ItemDesc")), "'", "&#39;") & " ")
            Response.Write("</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '--------------------------------------------------------------------------------------------
        End Sub
        Public Sub displayBillOfExchange()
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Bold'>&nbsp;Date&nbsp;</td>")
            Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>")
            'Response.Write("<input type='text' name='txtDate' id='txtDate' value='" & IIf(IsDBNull(dtHdr.Rows(0).Item("BillDate")), CommonFxn.DateCheck.DateToString(Now(), intDtFormat), CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BillDate"), intDtFormat)) & "' onblur='checkDate(this," & intDtFormat & ",1)' maxlength='10' class='InputNoBorder Questions' style='Width: 90px' />")
            'If Trim(strpRowID) <> "" Then
            '    Response.Write("<img style='CURSOR: pointer' onclick=javascript:ShowCalendar('D','txtDate','" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp'>")
            'End If
            Response.Write(FrontObject.GetC1DateTextHTML("txtDate", "hdDate", CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtHdr.Rows(0).Item("BillDate")), Now(), dtHdr.Rows(0).Item("BillDate"))), , Trim(strpRowID) <> "", True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")

            Response.Write("<td colspan='2' nowrap class='BorderRight BorderBottom Bold'>")
            Response.Write("&nbsp;&nbsp;<select id='CBOBillType' name='CBOBillType' style='Font-Size:x-small; Width:140px'>")
            Response.Write("<option value='0' " & IIf(dtHdr.Rows(0).Item("BillType") = "0", "selected", "") & ">Bill Of Exchange</option>")
            Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("BillType") = "1", "selected", "") & ">Drawn Under Collection</option>")
            Response.Write("</select>")
            Response.Write("&nbsp;&nbsp;<select id='CBOBillNumber' name='CBOBillNumber' style='Font-Size:x-small; Width:140px'>")
            Response.Write("<option value='0' " & IIf(dtHdr.Rows(0).Item("BillNumber") = "0", "selected", "") & ">First</option>")
            Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("BillNumber") = "1", "selected", "") & ">Second</option>")
            Response.Write("</select>")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
        Public Sub DisplayExport()

            If strRptType = "CANINV" Then
                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;Show Details&nbsp;</td>")
                Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions'>")
                Response.Write("&nbsp;<input type='checkbox' id='chkPO' name='chkPO'" & IIf(Val(dtHdr.Rows(0).Item("detail")) = 1, "checked", "") & " onclick='SetDetails()'/>")
                Response.Write("&nbsp;&nbsp;<select id='cboDetails' name='cboDetails' style='Width:140px'>")
                Response.Write("<option value='0' " & IIf(Trim(dtHdr.Rows(0).Item("ShowSetDetails")) = "0", "selected", "") & ">Item Level</option>")
                Response.Write("<option value='1' " & IIf(Trim(dtHdr.Rows(0).Item("ShowSetDetails")) = "1", "selected", "") & ">Set Level</option>")
                Response.Write("</select>")
                Response.Write("</td>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight  BorderBottom Questions Bold'>&nbsp;If Col 23 to 25 Not Applicable&nbsp;</td>")
                Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions'>")
                Response.Write("&nbsp;<input type='checkbox' id='chkCA' name='chkCA'" & IIf(Val(dtHdr.Rows(0).Item("NotApplicable")) = 1, "checked", "") & "/>")
                Response.Write("</td>")
                Response.Write("</tr>")
            ElseIf InStr("__SNGLENTRY__SNGLENTRY1__ADVCARGOINST__ADVCARGOINST1__VENSTAT__", "__" & Trim(strRptType) & "__") > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Bold'>&nbsp;Name Of Signatory&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>")
                Response.Write("<input type='text' name='txtICApprovedBy' id='txtICApprovedBy' maxlength='50'class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("ICApprovedBy"), "'", "&#39;") & "'/>")
                Response.Write("</td>")

                Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Designation&nbsp;</td>")
                Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<input type='text' name='txtICApprovedByDesignation' id='txtICApprovedByDesignation' maxlength='50' class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("ICApprovedByDesignation"), "'", "&#39;") & "'/>")
                Response.Write("</td>")
                Response.Write("</tr>")

                If strRptType = "ADVCARGOINST1" OrElse strRptType = "SNGLENTRY1" Then
                    Response.Write("<tr>")
                    Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom Bold'>&nbsp;Signatory Date&nbsp;</td>")
                    Response.Write("<td  style='width:40%'class='BorderRight BorderBottom' Colspan='3'>")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtSignatoryDate", "hdSignatoryDate", CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtHdr.Rows(0).Item("SignatoryDate")), Now, dtHdr.Rows(0).Item("SignatoryDate"))), , Trim(strpRowID) <> "", True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                    Response.Write("</td>")
                    Response.Write("</tr>")
                End If

                If Trim(strRptType) = "VENSTAT" OrElse Trim(strRptType) = "SNGLENTRY1" Then Exit Sub

            ElseIf InStr("__SHIPINST__", "__" & Trim(strRptType) & "__") > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
                Response.Write("&nbsp;Notify Party 1")
                Response.Write("</td>")
                Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions'>")
                Response.Write("&nbsp;<select id='cboNotify1' name='cboNotify1' style='Width:140px'>")
                Response.Write("<option value='10' " & IIf(dtHdr.Rows(0).Item("Notify1") = "10", "selected", "") & ">Ship To</option>")
                Response.Write("<option value='20' " & IIf(dtHdr.Rows(0).Item("Notify1") = "20", "selected", "") & ">Bill To</option>")
                Response.Write("<option value='30' " & IIf(dtHdr.Rows(0).Item("Notify1") = "30", "selected", "") & ">Notify</option>")
                Response.Write("</select>")
                Response.Write("</td>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
                Response.Write("&nbsp;Notify Party 2")
                Response.Write("</td>")
                Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions'>")
                Response.Write("&nbsp;<select id='cboNotify2' name='cboNotify2' style='Width:140px'>")
                Response.Write("<option value='10' " & IIf(dtHdr.Rows(0).Item("Notify2") = "10", "selected", "") & ">Ship To</option>")
                Response.Write("<option value='20' " & IIf(dtHdr.Rows(0).Item("Notify2") = "20", "selected", "") & ">Bill To</option>")
                Response.Write("<option value='30' " & IIf(dtHdr.Rows(0).Item("Notify2") = "30", "selected", "") & ">Notify</option>")
                Response.Write("</select>")
                Response.Write("</td>")
                Response.Write("</tr>")
                Response.Write("<tr>")
                Response.Write("<td colspan='2' nowrap style='width:10%' class='BorderRight BorderLeft BorderBottom Questions Bold'>")
                Response.Write("&nbsp;B/L Lading Consigneed To")
                Response.Write("<input type='radio' name='rdoBLLading' id='rdoBLLading' class='InputNoBorder Bold' " & IIf(dtHdr.Rows(0).Item("ConsigneedTo") = 0, "checked", "") & " onclick='SetOptionValue(0)'/>")
                Response.Write("&nbsp;To Order")
                Response.Write("<input type='radio' name='rdoBLLading' id='rdoBLLading' class='InputNoBorder Bold' " & IIf(dtHdr.Rows(0).Item("ConsigneedTo") = 1, "checked", "") & " onclick='SetOptionValue(0)'/>")
                Response.Write("</td>")
                Response.Write("<td nowrap style='width:10%' class='BorderRight BorderLeft BorderBottom Questions Bold'>")
                Response.Write("&nbsp;To Pay")
                Response.Write("</td >")
                Response.Write("<td nowrap style='width:10%' class='BorderRightGreen BorderBottomGreen'>")
                Response.Write("<input name='txtToPayDescr' id='txtToPayDescr' maxlength = '50' class='InputNoBorder Bold'  style = 'width:100%' value='" & Replace(Trim(dtHdr.Rows(0).Item("ToPayDescr")), "'", "&#39;") & "'>")
                Response.Write("</td>")
                Response.Write("</tr>")

            ElseIf Trim(strRptType) = "CERTORIGIN" Then

                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
                Response.Write("&nbsp;Form Type")
                Response.Write("</td>")
                Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions' >")
                Response.Write("<select name='cboFormType' id='cboFormType' class='InputNoBorder Questions XXSmall' style='width:120px' onchange='changeFormType()' >")
                Response.Write("<option selected value='0' selected>Form A</option>")
                Response.Write("<option value='1' >Form B</option>")
                Response.Write("</select>")
                Response.Write("</td>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom Questions Bold'>")
                Response.Write("&nbsp;<span id='spnFormType' >Means of Transport</span>")
                Response.Write("</td>")
                Response.Write("<td style='width:40%;' class='BorderBottom Questions' >")
                Response.Write("<input type='text' name='txtMeansOfTransport' id='txtMeansOfTransport' maxlength='250' class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("MeansOfTransport"), "'", "&#39;") & "'/>")
                Response.Write("<input type='text' name='txtGSPItemType' id='txtGSPItemType' maxlength='250' class='InputNoBorder' style='width:80%;display:none;' value='" & Replace(dtHdr.Rows(0).Item("GSPItemType"), "'", "&#39;") & "'/>")
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom Bold'>&nbsp;Name Of Signatory&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>")
                Response.Write("<input type='text' name='txtICApprovedBy' id='txtICApprovedBy' maxlength='50'class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("ICApprovedBy"), "'", "&#39;") & "'/>")
                Response.Write("</td>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom Bold'>&nbsp;Signatory Date&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtSignatoryDate", "hdSignatoryDate", CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtHdr.Rows(0).Item("SignatoryDate")), Now, dtHdr.Rows(0).Item("SignatoryDate"))), , Trim(strpRowID) <> "", True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
                Response.Write("&nbsp;Pre Printed")
                Response.Write("</td>")
                Response.Write("<td name='tdPrePrinted' id='tdPrePrinted' style='width:40%' class='BorderRight BorderBottom Questions'>")
                Response.Write("<table width='90%' cellpadding='0' cellspacing='0' >")
                Response.Write("<tr>")
                Response.Write("<td style='width:1%'>")
                Response.Write(FrontObject.BuildHTMLRadioList("Yes~0|No~1", "PrePrinted", Val(dtHdr.Rows(0).Item("PrePrinted")), , "", "javascript:changePrintType()", True))
                Response.Write("</td>")
                Response.Write("<td>&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write("</td>")

                Response.Write("<td nowrap name='tdBookNoCaption' id='tdBookNoCaption' style='width:10%; " & IIf(Val(dtHdr.Rows(0).Item("PrePrinted")) > 0, "display:none;", "") & "' class='BorderRight BorderBottom Questions Bold'>")
                Response.Write("&nbsp;Book No.")
                Response.Write("</td>")
                Response.Write("<td name='tdBookNoText' id='tdBookNoText' style='width:40%; " & IIf(Val(dtHdr.Rows(0).Item("PrePrinted")) > 0, "display:none;", "") & "' class='BorderBottom Questions'  >")
                Response.Write("<input type='text' name='txtBookNo' id='txtBookNo' maxlength='250' class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("BookNo"), "'", "&#39;") & "'/>")
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr name='tdRefNo' id='tdRefNo' style='" & IIf(Val(dtHdr.Rows(0).Item("PrePrinted")) > 0, "display:none;", "") & "'>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
                Response.Write("&nbsp;Reference Prefix")
                Response.Write("</td>")
                Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions' >")
                Response.Write("<input type='text' name='txtRefPrefix' id='txtRefPrefix' maxlength='250' class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("RefPrefix"), "'", "&#39;") & "'/>")
                Response.Write("</td>")

                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
                Response.Write("&nbsp;Reference No.")
                Response.Write("</td>")
                Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions' >")
                Response.Write("<input type='text' name='txtReferenceNo' id='txtReferenceNo' maxlength='250' class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("ReferenceNo"), "'", "&#39;") & "'/>")
                Response.Write("</td>")

                Response.Write("</tr>")

            ElseIf Trim(strRptType) = "DECLRGSP" Then

                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom Bold'>&nbsp;Name Of Signatory&nbsp;</td>")
                Response.Write("<td style='width:40%'class='BorderRight BorderBottom'>")
                Response.Write("<input type='text' name='txtICApprovedBy' id='txtICApprovedBy' maxlength='50'class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("ICApprovedBy"), "'", "&#39;") & "'/>")
                Response.Write("</td>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom Bold'>&nbsp;Signatory Date&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtSignatoryDate", "hdSignatoryDate", CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtHdr.Rows(0).Item("SignatoryDate")), Now, dtHdr.Rows(0).Item("SignatoryDate"))), , Trim(strpRowID) <> "", True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")

                Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Designation&nbsp;</td>")
                Response.Write("<td  style='width:40%' class='BorderRight BorderBottom' Colspan='3'>")
                Response.Write("<input type='text' name='txtICApprovedByDesignation' id='txtICApprovedByDesignation' maxlength='50' class='InputNoBorder' style='width:80%' value='" & IIf(dtHdr.Rows(0).Item("ICApprovedByDesignation") = "", "Accounts Executive", Replace(dtHdr.Rows(0).Item("ICApprovedByDesignation"), "'", "&#39;")) & "'/>")
                Response.Write("</td>")
                Response.Write("</tr>")

            End If

            Response.Write("<tr class = 'GroupHead'>")
            Response.Write("<td colspan='4'>")
            Response.Write("Item Description")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
            Response.Write("<textarea name='txtItemDesc' id='txtItemDesc' onblur='javascript:CheckTextAreaLength(this,200)' class='InputNoBorder'  style = 'width:100%' rows='3' cols='80'>")
            Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("ItemDesc")), "'", "&#39;") & " ")
            Response.Write("</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            If InStr("__SHIPINST__", "__" & Trim(strRptType) & "__") > 0 Then
                Response.Write("<tr class = 'GroupHead'>")
                Response.Write("<td colspan='4'>")
                Response.Write("Comments")
                Response.Write("</td>")
                Response.Write("</tr>")
                Response.Write("<tr>")
                Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<textarea name='txtComments' id='txtComments' onblur='javascript:CheckTextAreaLength(this,200)' class='InputNoBorder'  style = 'width:100%' rows='3' cols='80'>")
                Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("PrintRemarks")), "'", "&#39;") & " ")
                Response.Write("</textarea>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If


        End Sub
        Public Sub displayRoadChallan()
            ' ---- Challan No., Challan Date -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom Questions Bold'>&nbsp;Challan No.&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;")
            If CommonFxn.CodeGenerationLogic.IsFeedable("72") Then
                Response.Write("<input name='txtChallanNo' id='txtChallanNo' maxlength = '50' class='InputNoBorder Bold'  style = 'width:90%' value='" & Replace(Trim(dtHdr.Rows(0).Item("ChallanNo")), "'", "&#39;") & "'>")
            Else
                Response.Write(Replace(Trim(dtHdr.Rows(0).Item("ChallanNo")), "'", "&#39;"))
            End If
            Response.Write("</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight  BorderBottom Questions'>&nbsp;Challan Date&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderBottom Questions'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtChallanDt", "hdChallanDt", CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtHdr.Rows(0).Item("ChallanDt")), dtHdr.Rows(0).Item("InvDt"), dtHdr.Rows(0).Item("ChallanDt"))), , Trim(strpRowID) <> "", True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ---- Transport Name, Truck No.---------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Tranport Name</td>")

            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;")
            Response.Write("<input name='txtTransportName' id='txtTransportName' maxlength = '50' class='InputNoBorder'  style = 'width:90%' value='" & Replace(Trim(dtHdr.Rows(0).Item("TransportName")), "'", "&#39;") & "'>")
            Response.Write("</td>")

            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Truck No.&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;")
            Response.Write("<input name='txtTruckNo' id='txtTruckNo' maxlength = '50' class='InputNoBorder'  style = 'width:90%' value='" & Replace(Trim(dtHdr.Rows(0).Item("TruckNo")), "'", "&#39;") & "'>")
            Response.Write("</td>")

            Response.Write("</tr>")

            ' ---- GRRRNo, GRRR Date ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;GR/RR Number</td>")

            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;")
            Response.Write("<input name='txtGRRRNo' id='txtGRRRNo' maxlength = '50' class='InputNoBorder'  style = 'width:90%' value='" & Replace(Trim(dtHdr.Rows(0).Item("GRRRNo")), "'", "&#39;") & "'>")
            Response.Write("</td>")

            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;GR/RR Date&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtGRRRDate", "hdGRRRDate", CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtHdr.Rows(0).Item("GRRRDate")), Now(), dtHdr.Rows(0).Item("GRRRDate"))), , Trim(strpRowID) <> "", True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Bold'>&nbsp;Name Of Signatory&nbsp;</td>")
            Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>")
            Response.Write("<input type='text' name='txtICApprovedBy' id='txtICApprovedBy' maxlength='50'class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("ICApprovedBy"), "'", "&#39;") & "'/>")
            Response.Write("</td>")

            Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Designation&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
            Response.Write("<input type='text' name='txtICApprovedByDesignation' id='txtICApprovedByDesignation' maxlength='50' class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("ICApprovedByDesignation"), "'", "&#39;") & "'/>")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ---- Delivery At ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Bold'>&nbsp;Delivery At&nbsp;</td>")
            Response.Write("<td colspan='3' style='width:40%'class='BorderRight BorderBottom'>")
            Response.Write("<input type='text' name='txtDeliveryAt' id='txtDeliveryAt' maxlength='50'class='InputNoBorder' style='width:40%' value='" & Replace(dtHdr.Rows(0).Item("DeliveryAt"), "'", "&#39;") & "'/>")
            Response.Write("</td>")

            'Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;&nbsp;</td>")
            'Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
            'Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr class = 'GroupHead'>")
            Response.Write("<td colspan='4'>")
            Response.Write("Item Description")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
            Response.Write("<textarea name='txtItemDesc' id='txtItemDesc' onblur='javascript:CheckTextAreaLength(this,200)' class='InputNoBorder'  style = 'width:100%' rows='3' cols='80'>")
            Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("ItemDesc")), "'", "&#39;") & " ")
            Response.Write("</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")


        End Sub
        ' Display General Invoice Data Added By Niraj 26 Mar 2015
        Public Sub DisplayGeneralInvoice()

            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Invoice No  -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Invoice No.&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("InvoiceNo")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>Vendor Invoice No.&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & dtHdr.Rows(0).Item("VendorInvoiceNo") & "</td>")
            Response.Write("</tr>")

            ' ---- Company Nmae And Invoice Date -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp; Company Name &nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("CompanyName")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Invoice date &nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & dtHdr.Rows(0).Item("InvoiceDate") & "</td>")
            Response.Write("</tr>")


            ' ---- Invoice Descr and Invoice Date-----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp; Invoice Descr &nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("invoiceDescription")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")




        End Sub
        ' Display VPO Invoice Data Added By Amit Tiwari On 26-Mar-2015
        Public Sub DisplayVPOInvoice()

            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Invoice No, Vendor Invoice No  -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Invoice No.&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("InvoiceNo")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>Vendor Invoice No.&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & dtHdr.Rows(0).Item("VendorInvoiceNo") & "</td>")
            Response.Write("</tr>")

            ' ---- Company Name And Invoice Date -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp; Company Name &nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("CompanyName")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Invoice Date &nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & dtHdr.Rows(0).Item("InvoiceDate") & "</td>")
            Response.Write("</tr>")


            ' ---- Party Name -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp; Party &nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("Party")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

        End Sub
        ' Display Fabric Inspection Added By Amit Tiwari On 08-May-2015
        Public Sub DisplayFabricInspection()

            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Vendor Name, Inspection Date  -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Vendor Name&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Inspection Date&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & dtHdr.Rows(0).Item("InspectionDt") & "</td>")
            Response.Write("</tr>")

            ' ---- Customer-Buyer, Inspection Result -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Buyer Name&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("Customer")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Inspection Result&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & dtHdr.Rows(0).Item("InspectionResult") & "</td>")
            Response.Write("</tr>")


            ' ---- QA Person Name -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;QA Person&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("QR")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

        End Sub

        Public Sub DisplayEnq() 'Added by Niraj 29-04-2016

            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Customer Name | EnquiryDate  -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Customer Name&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("Customer")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Enquiry Date&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & dtHdr.Rows(0).Item("EnquiryDt") & "</td>")
            Response.Write("</tr>")

            ' ---- Team | MR-----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Team&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("Team")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;MR&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & dtHdr.Rows(0).Item("MR") & "</td>")
            Response.Write("</tr>")

            Response.Write("</table>")

        End Sub
#End Region

#Region "Get Data "
        Private Function GetInvoiceReportData() As Boolean
            Dim blnHdrDirty As Boolean
            Dim chkValue As Integer
            chkValue = 0
            If Trim(strRptType) = "INSPCERT0" Or Trim(strRptType) = "INSPCERT1" Or Trim(strRptType) = "INSPCERT2" Or Trim(strRptType) = "INSPCERT3" Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICDate", Trim(Request("txtDate")), blnHdrDirty, "D")
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICInspectionDate", Trim(Request("txtInspectionDate")), blnHdrDirty, "D")
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICSign1", Trim(Request("cboICSign1")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICSign2", Trim(Request("cboICSign2")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICDateCaption", Trim(Request("txtICDateCaption")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICInspDateCaption", Trim(Request("txtICInspDateCaption")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICStationary", Trim(Request("cboICStationary")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICName", Trim(Request("txtName")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICDesignation", Trim(Request("txtDesignation")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICText", Trim(Request("txtICText")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICApprovedBy", Trim(Request("txtICApprovedBy")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICApprovedByDesignation", Trim(Request("txtICApprovedByDesignation")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PrintRemarks", Trim(Request("txtPrintRemarks")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DiscountEffect", Val(Request("CBODiscountEffect")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DiscountCaption", Trim(Request("txtDiscountCaption")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DiscountAmount", Val(Request("txtDiscountAmount")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ForwarderID", Trim(Request("cboForwarder")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DeliveryAddress", Trim(Request("txtDeliveryAddress")), blnHdrDirty)
            ElseIf InStr("__SHIPINV__SHIPINV1__PACKLISTCARTON__PACKLISTCONS__PACKLISTCONS1__", "__" & Trim(strRptType) & "__") > 0 Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShowSetDetails", IIf(Request("chkPO") = "on", 1, 0), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OrderNo", Trim(Request("txtOrderNo")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DeliveryAddress", Trim(Request("txtDeliveryAddress")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IncludePhoneFax", IIf(Request("chkPhoneFax") = "on", 1, 0), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDesc", Trim(Request("txtItemDesc")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ToPayDescr", Trim(Request("txtToPayDescr")), blnHdrDirty)
                If strRptType = "PACKLISTCONS1" OrElse strRptType = "SHIPINV1" Then blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICApprovedByDesignation", Trim(Request("txtICApprovedByDesignation")), blnHdrDirty)
                If strRptType = "SHIPINV1" Then blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IncludeBankDetail", IIf(Request("chkBankAddress") = "on", 1, 0), blnHdrDirty)
                If CommonFxn.GetValidationValue(79) > 0 AndAlso strRptType <> "PACKLISTCONS1" Then
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShowItemDim", IIf(Request("chkItemDim") = "on", 1, 0), blnHdrDirty)
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShowBarCode", IIf(Request("chkBarCode") = "on", 1, 0), blnHdrDirty)
                End If
            ElseIf InStr("__CANINV__", "__" & Trim(strRptType) & "__") > 0 Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "NotApplicable", IIf(Request("chkCA") = "on", 1, 0), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDesc", Trim(Request("txtItemDesc")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShowSetDetails", Val(Request("cboDetails")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Detail", IIf(Request("chkPO") = "on", 1, 0), blnHdrDirty)
            ElseIf InStr("__SNGLENTRY__SNGLENTRY1__ADVCARGOINST__ADVCARGOINST1__VENSTAT__", "__" & Trim(strRptType) & "__") > 0 Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICApprovedBy", Trim(Request("txtICApprovedBy")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICApprovedByDesignation", Trim(Request("txtICApprovedByDesignation")), blnHdrDirty)
                If strRptType = "ADVCARGOINST1" OrElse strRptType = "SNGLENTRY1" Then blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SignatoryDate", Trim(Request("txtSignatoryDate")), blnHdrDirty, "D")
                If Trim(strRptType) <> "VENSTAT" AndAlso Trim(strRptType) <> "SNGLENTRY1" Then blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDesc", Trim(Request("txtItemDesc")), blnHdrDirty)
            ElseIf InStr("__BILLEX__", "__" & Trim(strRptType) & "__") > 0 Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BillDate", Trim(Request("txtDate")), blnHdrDirty, "D")
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BillType", Val(Request("CBOBilltype")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BillNumber", Val(Request("CBOBillNumber")), blnHdrDirty)
            ElseIf InStr("__SHIPINST__", "__" & Trim(strRptType) & "__") > 0 Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ConsigneedTo", Val(Request("hdOptValue")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Notify1", Trim(Request("CboNotify1")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Notify2", Trim(Request("CboNotify2")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ToPayDescr", Trim(Request("txtToPayDescr")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PrintRemarks", Trim(Request("txtComments")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDesc", Trim(Request("txtItemDesc")), blnHdrDirty)
            ElseIf InStr("__CERTORIGIN__", "__" & Trim(strRptType) & "__") > 0 Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MeansOfTransport", Trim(Request("txtMeansOfTransport")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "GSPItemType", Trim(Request("txtGSPItemType")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICApprovedBy", Trim(Request("txtICApprovedBy")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PrePrinted", Val(Request("hdPrePrinted")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDesc", Trim(Request("txtItemDesc")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SignatoryDate", Trim(Request("txtSignatoryDate")), blnHdrDirty, "D")
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ReferenceNo", Trim(Request("txtReferenceNo")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RefPrefix", Trim(Request("txtRefPrefix")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BookNo", Trim(Request("txtBookNo")), blnHdrDirty)
            ElseIf InStr("__DECLRGSP__", "__" & Trim(strRptType) & "__") > 0 Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICApprovedBy", Trim(Request("txtICApprovedBy")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SignatoryDate", Trim(Request("txtSignatoryDate")), blnHdrDirty, "D")
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDesc", Trim(Request("txtItemDesc")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICApprovedByDesignation", Trim(Request("txtICApprovedByDesignation")), blnHdrDirty)
            ElseIf Trim(strRptType) = "RDCHALLAN" Then
                If CommonFxn.CodeGenerationLogic.IsFeedable("72") Then blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ChallanNo", Trim(Request("txtChallanNo")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ChallanDt", Trim(Request("txtChallanDt")), blnHdrDirty, "D")
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TransportName", Trim(Request("txtTransportName")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TruckNo", Trim(Request("txtTruckNo")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "GRRRNo", Trim(Request("txtGRRRNo")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "GRRRDate", Trim(Request("txtGRRRDate")), blnHdrDirty, "D")
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICApprovedBy", Trim(Request("txtICApprovedBy")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICApprovedByDesignation", Trim(Request("txtICApprovedByDesignation")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDesc", Trim(Request("txtItemDesc")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DeliveryAt", Trim(Request("txtDeliveryAt")), blnHdrDirty)
            End If
            Return blnHdrDirty
        End Function
#End Region

#Region "Save data"
        Private Function SaveShippingReportData() As Boolean
            Dim strSQL As String
            Dim strExtraCol As String
            strSQL = "" : strExtraCol = ""

            If Trim(strRptType) = "INSPCERT0" Or Trim(strRptType) = "INSPCERT1" Or Trim(strRptType) = "INSPCERT2" Or Trim(strRptType) = "INSPCERT3" Then
                strSQL = " Update InvoiceHdr Set" & _
                " ICDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ICDate"), intDtFormat), intDtFormat) & " ," & _
                " ICName = " & IIf(Trim(dtHdr.Rows(0).Item("ICName")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICName")), "'", "''") & "'") & " ," & _
                " ICDesignation = " & IIf(Trim(dtHdr.Rows(0).Item("ICDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICDesignation")), "'", "''") & "'") & " ," & _
                " ICText =" & IIf(Trim(dtHdr.Rows(0).Item("ICText")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICText")), "'", "''") & "'") & " ," & _
                " PrintRemarks ='" & Replace(Trim(dtHdr.Rows(0).Item("PrintRemarks")), "'", "''") & "'," & _
                " ICApprovedBy =" & IIf(Trim(dtHdr.Rows(0).Item("ICApprovedBy")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICApprovedBy")), "'", "''") & "'") & " ," & _
                " ICInspectionDate =" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ICInspectionDate"), intDtFormat), intDtFormat) & " ," & _
                " ICSign1 =" & IIf(Trim(dtHdr.Rows(0).Item("ICSign1")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICSign1")), "'", "''") & "'") & " ," & _
                " ICSign2 =" & IIf(Trim(dtHdr.Rows(0).Item("ICSign2")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICSign2")), "'", "''") & "'") & " ," & _
                " ICDateCaption =" & IIf(Trim(dtHdr.Rows(0).Item("ICDateCaption")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICDateCaption")), "'", "''") & "'") & " ," & _
                " ICInspDateCaption =" & IIf(Trim(dtHdr.Rows(0).Item("ICInspDateCaption")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICInspDateCaption")), "'", "''") & "'") & " ," & _
                " ICStationary = " & Val(dtHdr.Rows(0).Item("ICStationary")) & ", " & _
                " ICApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("ICApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICApprovedByDesignation")), "'", "''") & "'") & " ," & _
                " AddtionalDiscountPrintingEffect =" & Val(dtHdr.Rows(0).Item("DiscountEffect")) & " ," & _
                " AddtionalDiscountPrintingCaption = " & IIf(Trim(dtHdr.Rows(0).Item("DiscountCaption")) = "", "''", "'" & Replace(Trim(dtHdr.Rows(0).Item("DiscountCaption")), "'", "''") & "'") & " ," & _
                " AddtionalDiscountPrintingValue = " & Val(dtHdr.Rows(0).Item("DiscountAmount")) & ", " & _
                " ForwarderID =" & IIf(Trim(dtHdr.Rows(0).Item("ForwarderID")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ForwarderID")), "'", "''") & "'") & " ," & _
                " DeliveryAddress=" & IIf(Trim(dtHdr.Rows(0).Item("DeliveryAddress")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("DeliveryAddress")), "'", "''") & "'") & " " & _
                " Where pRowID='" & Trim(strpRowID) & "' "
            ElseIf InStr("__SHIPINV__SHIPINV1__PACKLISTCARTON__PACKLISTCONS__PACKLISTCONS1__", "__" & Trim(strRptType) & "__") > 0 Then
                strSQL = " Update InvoiceHdr Set " & _
                " ShowSetDetails =" & Val(dtHdr.Rows(0).Item("ShowSetDetails")) & ", " & _
                " OrderNo='" & Replace(Trim(dtHdr.Rows(0).Item("OrderNo")), "'", "''") & "'," & _
                " DeliveryAddress='" & Replace(Trim(dtHdr.Rows(0).Item("DeliveryAddress")), "'", "''") & "', " & _
                " ChKPhoneFax =" & Val(dtHdr.Rows(0).Item("IncludePhoneFax")) & " ," & _
                " ItemDesc ='" & Replace(Trim(dtHdr.Rows(0).Item("ItemDesc")), "'", "''") & "'," & _
                " ToPayDescr= " & IIf(Trim(dtHdr.Rows(0).Item("ToPayDescr")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ToPayDescr")), "'", "''") & "'") & " "
                If CommonFxn.GetValidationValue(79) > 0 AndAlso strRptType <> "PACKLISTCONS1" Then
                    strSQL &= ",ShowItemDim=" & Val(dtHdr.Rows(0).Item("ShowItemDim")) & " " & _
                         ",ShowBarCode=" & Val(dtHdr.Rows(0).Item("ShowBarCode")) & " "
                End If
                If strRptType = "PACKLISTCONS1" OrElse strRptType = "SHIPINV1" Then strSQL &= ", ICApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("ICApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICApprovedByDesignation")), "'", "''") & "'") & " "
                If strRptType = "SHIPINV1" Then strSQL &= ", ChKBankDetail =" & Val(dtHdr.Rows(0).Item("IncludeBankDetail")) & " "

                strSQL &= " Where pRowID='" & Trim(strpRowID) & "' "
            ElseIf InStr("__CANINV__", "__" & Trim(strRptType) & "__") > 0 Then
                strSQL = " Update InvoiceHdr Set " & _
                " ItemDesc ='" & Replace(Trim(dtHdr.Rows(0).Item("ItemDesc")), "'", "''") & "'," & _
                " NotApplicable =" & Val(dtHdr.Rows(0).Item("NotApplicable")) & ", " & _
                " Detail = " & Val(dtHdr.Rows(0).Item("Detail")) & ", " & _
                " ShowSetDetails = " & Val(dtHdr.Rows(0).Item("ShowSetDetails")) & " " & _
                " Where pRowID='" & Trim(strpRowID) & "' "
            ElseIf InStr("__SNGLENTRY__SNGLENTRY1__ADVCARGOINST__ADVCARGOINST1__VENSTAT__", "__" & Trim(strRptType) & "__") > 0 Then
                strSQL = " Update InvoiceHdr Set "
                If Trim(strRptType) <> "VENSTAT" AndAlso Trim(strRptType) <> "SNGLENTRY1" Then strSQL &= " ItemDesc ='" & Replace(Trim(dtHdr.Rows(0).Item("ItemDesc")), "'", "''") & "', "
                strSQL &= " ICApprovedBy =" & IIf(Trim(dtHdr.Rows(0).Item("ICApprovedBy")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICApprovedBy")), "'", "''") & "'") & " ," & _
                " ICApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("ICApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICApprovedByDesignation")), "'", "''") & "'") & " " & _
                " " & IIf(strRptType = "ADVCARGOINST1" OrElse strRptType = "SNGLENTRY1", ",SignatoryDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("SignatoryDate"), intDtFormat), intDtFormat), "") & " " & _
                " Where pRowID='" & Trim(strpRowID) & "' "
            ElseIf InStr("__CERTORIGIN__", "__" & Trim(strRptType) & "__") > 0 Then
                strSQL = " Update InvoiceHdr Set " & _
                " MeansOfTransport =" & IIf(Trim(dtHdr.Rows(0).Item("MeansOfTransport")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("MeansOfTransport")), "'", "''") & "'") & " ," & _
                " GSPItemType =" & IIf(Trim(dtHdr.Rows(0).Item("GSPItemType")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("GSPItemType")), "'", "''") & "'") & " ," & _
                " ICApprovedBy =" & IIf(Trim(dtHdr.Rows(0).Item("ICApprovedBy")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICApprovedBy")), "'", "''") & "'") & " ," & _
                " PrePrinted =" & Val(dtHdr.Rows(0).Item("PrePrinted")) & ", " & _
                " SignatoryDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("SignatoryDate"), intDtFormat), intDtFormat) & " ," & _
                " ReferenceNo =" & IIf(Trim(dtHdr.Rows(0).Item("ReferenceNo")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ReferenceNo")), "'", "''") & "'") & " ," & _
                " RefPrefix =" & IIf(Trim(dtHdr.Rows(0).Item("RefPrefix")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("RefPrefix")), "'", "''") & "'") & " ," & _
                " BookNo =" & IIf(Trim(dtHdr.Rows(0).Item("BookNo")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("BookNo")), "'", "''") & "'") & " ," & _
                " ItemDesc ='" & Replace(Trim(dtHdr.Rows(0).Item("ItemDesc")), "'", "''") & "'" & _
                " Where pRowID='" & Trim(strpRowID) & "' "
            ElseIf InStr("__DECLRGSP__", "__" & Trim(strRptType) & "__") > 0 Then
                strSQL = " Update InvoiceHdr Set " & _
                " ICApprovedBy =" & IIf(Trim(dtHdr.Rows(0).Item("ICApprovedBy")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICApprovedBy")), "'", "''") & "'") & " ," & _
                " SignatoryDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("SignatoryDate"), intDtFormat), intDtFormat) & " ," & _
                " ItemDesc ='" & Replace(Trim(dtHdr.Rows(0).Item("ItemDesc")), "'", "''") & "'," & _
                " ICApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("ICApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICApprovedByDesignation")), "'", "''") & "'") & " " & _
                " Where pRowID='" & Trim(strpRowID) & "' "
            ElseIf InStr("__BILLEX__", "__" & Trim(strRptType) & "__") > 0 Then
                strSQL = " Update InvoiceHdr Set " & _
                " BillDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BillDate"), intDtFormat), intDtFormat) & " ," & _
                " BillType =" & Val(dtHdr.Rows(0).Item("BillType")) & ", " & _
                " Billnumber =" & Val(dtHdr.Rows(0).Item("Billnumber")) & " " & _
                " Where pRowID='" & Trim(strpRowID) & "' "
            ElseIf InStr("__SHIPINST__", "__" & Trim(strRptType) & "__") > 0 Then
                strSQL = " Update InvoiceHdr Set" & _
                " Notify1 = '" & Trim(dtHdr.Rows(0).Item("Notify1")) & "', " & _
                " Notify2 = '" & Trim(dtHdr.Rows(0).Item("Notify2")) & "', " & _
                " ConsigneedTo = " & Val(dtHdr.Rows(0).Item("ConsigneedTo")) & ", " & _
                " ToPayDescr= " & IIf(Trim(dtHdr.Rows(0).Item("ToPayDescr")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ToPayDescr")), "'", "''") & "'") & ", " & _
                " PrintRemarks  = '" & Replace(Trim(dtHdr.Rows(0).Item("PrintRemarks")), "'", "''") & "', " & _
                " ItemDesc ='" & Replace(Trim(dtHdr.Rows(0).Item("ItemDesc")), "'", "''") & "'" & _
                " Where pRowId='" & Trim(strpRowID) & "' "

            ElseIf InStr("__RDCHALLAN__", "__" & Trim(strRptType) & "__") > 0 Then
                strSQL = " Update InvoiceHdr Set"
                If CommonFxn.CodeGenerationLogic.IsFeedable("72") Then strSQL &= " ChallanNo = '" & Replace(Trim(dtHdr.Rows(0).Item("ChallanNo")), "'", "''") & "',"
                strSQL &= "" & _
                " ChallanDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanDt"), intDtFormat), intDtFormat) & " ," & _
                " TransportName = '" & Replace(Trim(dtHdr.Rows(0).Item("TransportName")), "'", "''") & "', " & _
                " TruckNo = '" & Replace(Trim(dtHdr.Rows(0).Item("TruckNo")), "'", "''") & "', " & _
                " GRRRNo = '" & Replace(Trim(dtHdr.Rows(0).Item("GRRRNo")), "'", "''") & "', " & _
                " GRRRDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("GRRRDate"), intDtFormat), intDtFormat) & " ," & _
                " ICApprovedBy =" & IIf(Trim(dtHdr.Rows(0).Item("ICApprovedBy")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICApprovedBy")), "'", "''") & "'") & " ," & _
                " ICApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("ICApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICApprovedByDesignation")), "'", "''") & "'") & ", " & _
                " ItemDesc ='" & Replace(Trim(dtHdr.Rows(0).Item("ItemDesc")), "'", "''") & "'," & _
                " DeliveryAt = '" & Replace(Trim(dtHdr.Rows(0).Item("DeliveryAt")), "'", "''") & "', " & _
                " ChallanPrintDt = GETDATE()" & _
                " Where pRowId='" & Trim(strpRowID) & "' "

            End If
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
            Return True
        End Function
#End Region

#End Region

#Region " PO Related "
        Private Sub LoadPOReportData()
            Dim strQry As String
            Dim strPOTypeDescr As String

            strPOTypeDescr = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")

            ' -- Load Invoice Header -----------------------------------------------
            strQry = "Select POHdr.pRowID, POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.IIPONO, POHdr.BuyerPODt,POHdr.recAddDt, POHdr.Status,ISNULL(POHdr.POType,0) as POType," & _
                " ISNULL(POHdr.VendorID,'') As VendorID,ISNULL(POHdr.CompanyID,'') As CompanyID,ISNULL(POHdr.CustomerID,'') As CustomerID," & _
                " VendorName = (Case ISNULL(gdVendor.Name,'') When '' Then ISNULL(gdVendor.DisplayName,'') Else ISNULL(gdVendor.Name,'') End), " & _
                " CompanyName = (Case ISNULL(gdCompany.Name,'') When '' Then ISNULL(gdCompany.DisplayName,'') Else ISNULL(gdCompany.Name,'') End), " & _
                " CustomerName = (Case ISNULL(gdCustomer.Name,'') When '' Then ISNULL(gdCustomer.DisplayName,'') Else ISNULL(gdCustomer.Name,'') End), " & _
                " /* ------ Values ---------------------------*/ " & _
                " ISNULL(POHdr.CurrencyID , '') As CurrencyID, " & _
                " Case GenCurr.Abbrv  When '' Then GenCurr.MainDescr Else GenCurr.Abbrv End As Currency, " & _
                "/* ------ Misc -----------------------------*/  " & _
                " ISNULL(LogUM.UserName,'') As LoginUserName, " & _
                " PoHdr.Caption As  Caption," & _
                " POHdr.ShowSetDetails,ISNULL(POHdr.CertificateOrOriginReq,0) As CertificateOfOrigin," & _
                " ISNULL(ShowShipTo,0) as ShowShipTo, PORemarks, PORemarks1, POTnC, " & _
                " ISNULL(POHdr.PINo,'') As PINo, POHdr.PIDate, " & _
                " ISNULL(POHdr.PIApprovedByDesignation,'') As PIApprovedByDesignation, POHdr.HODate, " & _
                " ISNULL(POHdr.Partshipment, 0) As Partshipment, ISNULL(POHdr.Transhipment, 0) As Transhipment " & _
                " " & _
                " From POHdr POHdr  " & _
                " Left Join AssoHeader gdVendor on gdVendor.pRowID = POHdr.VendorID  " & _
                " Left Join AssoHeader gdCompany on gdCompany.pRowID = POHdr.CompanyID  " & _
                " Left Join AssoHeader gdCustomer on gdCustomer.pRowID = POHdr.CustomerID  " & _
                " Left Join UserMaster LogUM On LogUM.pUserID ='" & Trim(CommonFxn.User.ID) & "' " & _
                " Left Join GenMst GenCurr on GenCurr.pGenRowID=POHdr.CurrencyID and GenCurr.GenID = '180' And GenCurr.recEnable = 1  " & _
                " Where POHdr.pRowID = '" & Trim(strpRowID) & "'"

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

            ' Written by Ashish Junior to Set Caption on Basis of POType and  in Case of Performa Invoice For Multitech
            If dtHdr.Rows.Count <> 0 Then
                If Trim(dtHdr.Rows(0).Item("Caption")) = "" Then
                    If InStr("__PISheet__PISHEETGBSL__", "__" & Trim(strRptType) & "__") > 0 Then
                        dtHdr.Rows(0).Item("Caption") = "Performa Invoice"
                    Else
                        dtHdr.Rows(0).Item("Caption") = CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtHdr.Rows(0).Item("PoType")) > 50, "76~31~01", "76~21~01"))
                    End If
                End If
            End If

            If Trim(strRptType) = "PISHEETGBSL" Then      ' Add PO Terms and Conditions for Print PO Sheet Detail - ACB on 11-Nov-2014 By Amit Tiwari
                Dim strvalue As String
                strvalue = ""
                strvalue = " * PAYMENT " & Chr(13) & _
                           " * AGAINST CAD FOR THE ORDER PLACEC IN FAVOR OF OUR BANK ACCOUNT AS UNDER" & Chr(13) & _
                           " * BANK DETAILS:" & Chr(13) & _
                           " * OCBC BANK (HONG KONG) LIMITED " & Chr(13) & _
                           " * 1/F, EASTERN CENTRAL PLAZA" & Chr(13) & _
                           " * 3 YIU HING ROAD, SHAUKEIWAN, HONG KONG " & Chr(13) & _
                           " * ACCOUNT NUMBER: 592416831" & Chr(13) & _
                           " * SWIFT CODE: WIHBHKHH " & Chr(13) & _
                           " * TRANSPORT INSURANCE " & Chr(13) & _
                           " * THE BUYER WILL TAKE THE NECESSARY TRANSIT INSURANCE FOR ALL THE GOODS ONCE OUT OF THE FACTORY UPTO THE WAREHOUSE AND DESTINATION OF BUYER " & Chr(13) & _
                           " * ACCEPTED" & Chr(13)

                dtHdr.Rows(0).Item("POTnc") = Trim(strvalue)
            End If
        End Sub

        ' Load Vendor PO Report Data By Amit Tiwari On 22-Oct-2014
        Private Sub LoadVPOReportData()
            Dim strQry As String

            ' -- Load Header -----------------------------------------------
            strQry = "Select VPOHdr.pRowID, " & _
            " VPOHdr.IIVPONO, VPOHdr.VPODate, VPOHdr.recAddDt, VPOHdr.Status, ISNULL(VPOHdr.VPOTypeID,0) as VPOType, ISNULL(VPOHdr.VendorID,'') As VendorID, " & _
            " ISNULL(VPOHdr.CompanyID,'') As CompanyID, ISNULL(VPOHdr.DelvDate, '') As DelvDate, Isnull(PUnit.MainDescr,'') As DPlace, " & _
            " VendorName = (Case ISNULL(gdVendor.Name,'') When '' Then ISNULL(gdVendor.DisplayName,'') Else ISNULL(gdVendor.Name,'') End),  " & _
            " CompanyName = (Case ISNULL(gdCompany.Name,'') When '' Then ISNULL(gdCompany.DisplayName,'') Else ISNULL(gdCompany.Name,'') End),  " & _
            " ISNULL(VPOHdr.CurrencyID , '') As CurrencyID,  Case GenCurr.Abbrv  When '' Then GenCurr.MainDescr Else GenCurr.Abbrv End As Currency, " & _
            " ISNULL(LogUM.UserName,'') As LoginUserName, VPOHdr.DelvPlace As [Delivery Place], VPOHdr.DelvDate As [Delivery Date], "
            strQry &= IIf(strRptType = "36", "Isnull(Ven.pGenRowID,'')+' - '+Ven.MainDescr As Vendor, ", "Isnull(Ven.pRowID,'')+' - '+Ven.DisplayName As Vendor, ") & _
            " VPOHdr.VPORemark " & _
            " From VPOHdr VPOHdr   "
            strQry &= IIf(strRptType = "36", " Left JOIN GenMst Ven On Ven.pGenRowID = VPOHdr.VendorID And Ven.GenID='445' And numVal3 = 1 ", " Left JOIN AssoHeader Ven On Ven.pRowID = VPOHdr.VendorID ") & _
            " Left Join AssoHeader gdVendor on gdVendor.pRowID = VPOHdr.VendorID   " & _
            " Left Join AssoHeader gdCompany on gdCompany.pRowID = VPOHdr.CompanyID   " & _
            " Left Join UserMaster LogUM On LogUM.pUserID ='" & Trim(CommonFxn.User.ID) & "' " & _
            " Left Join GenMst PUnit On PUnit.pGenRowID = VPOHdr.DelvPlace " & _
            " Left Join GenMst GenCurr on GenCurr.pGenRowID=VPOHdr.CurrencyID and GenCurr.GenID = '180' And GenCurr.recEnable = 1  " & _
            " Where VPOHdr.pRowID = '" & Trim(strpRowID) & "'"

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

            'If Trim(strRptType) = "01" Or Trim(strRptType) = "11" Or Trim(strRptType) = "31" Or Trim(strRptType) = "36") = "" Then
            '    Dim strvalue As String
            '    strvalue = ""
            '    strvalue = " * KINDLY CONFIRM ACCEPTANCE OF THIS PO PER RETURN FAX WITH DULY SIGNED AND STAMPED COPY. " & Chr(13) & _
            '               " * IF ABOVE COPIES ARE NOT CONFIRMED WITHIN 48HRS.VENDOR WILL BE RESPONSIBLE FOR DELAYS AND OTHER CIRCUMTANCES." & Chr(13) & _
            '               " * VOLUME DETAILS AND DELIVERY DATES FOR PRODUCTION SAMPLE APPROVAL SHOULD BE PROVIDED WITHIN ONE WEEK FROM THE DATE OF ORDER ISSUED." & Chr(13) & _
            '               " * ALL ITEMS NEEDS TO BE PACKAGED SAFELY AND SHOULD PASS DROP TEST. " & Chr(13) & _
            '               " * PACKAGING MATERIAL INCLUDING TAGS ETC WHEREEVER REQUIRED ARE INCLUDED IN THE COST IF NOT PLEASE CONFIRM WITHIN 48 HRS." & Chr(13) & _
            '               " * DISCUSSIONS RELATED TO EXTENSIONS AND APPROVALS ON PRODUCTION SAMPLES ARE COMPLETELY AT BUYERS DISCREATION.CANCELLATION AT VENDORS END AFTER ORDER ACCEPTANCE IS NOT ALLOWED. " & Chr(13) & _
            '               " * DELAY IN ORDERS FROM COMMITTED DATE CAN RESULT IN SHIPPING OF GOODS AT VENDORS EXPENSE." & Chr(13)
            'End If
        End Sub

        ' Load PO MRP Report Data By Amit Tiwari On 20-Nov-2014
        Private Sub LoadPOMRPReportData()
            Dim strQry As String

            ' -- Load Header -----------------------------------------------
            strQry = " Select distinct POHdr.POType, POHdr.pRowID As POID, POItemDtl.poItemhdrID,  POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                     " POHdr.BuyerPODt, POHdr.IIPONo,  POHdr.ReciptDate,  POHdr.CustomerID, cust.DisplayName As CustomerName,  POHdr.VendorID, vend.DisplayName As VendorName,  " & _
                     " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, ISNULL(co.CIN,'') As Company_CIN, ISNULL(POHdr.MRTeam,'') As MRTeam,  POItemHdr.pRowID As ItemHdrRowID,  POItemHdr.Qty As SetQty,  " & _
                     " ISNULL(POItemHdr.ItemSet,'') As ItemSet, POItemHdr.CustomerItemRef, POItemHdr.BarCodeCaption+' '+ POItemHdr.UPCNo as UPCNo, POItemHdr.CustomerItemDescr, POItemHdr.DeliveryDt, " & _
                     " POItemHdr.ConfirmDelDt, POItemHdr.ShipTargetDt, POItemHdr.ExtendedDt, POItemDtl.QtySet,  ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) As TnAID, " & _
                     " ISNULL(TnAMst.ProdRoute,'') As TnADescr, ISNULL(TnAMst.CalenderDays,0) As TnADays, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, POMRPHdr.OveragePer, " & _
                     " POMRPHdr.OverageQty, Itm.ItemNo, Itm.ItemDescr, Convert(Varchar(2000),'') As ReportName " & _
                     " From POItemDtl Inner Join POMRPHdr on POItemDtl.pRowID=POMRPHdr.POItemDtlID  Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID  Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID" & _
                     " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID  Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID  Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID  " & _
                     " Left Join AssoHeader co on co.pRowID = POHdr.CompanyID  Left Join ItemMst itmSet on itmSet.pRowID = POItemHdr.ItemID  Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010'  " & _
                     " Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010'  Left Join GenMst gdProd On gdProd.pGenRowID = itm.ProdID And gdProd.GenID ='035'  " & _
                     " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,gdProd.ChrVal2))  Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = POItemHdr.SOItemDtlID  " & _
                     " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID  Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                     " Where " & IIf(strRptType = "GeneralOrderTracking", "POMRPHdr.pRowID", "POItemDtl.pRowID") & " = '" & Trim(strpRowID) & "' "

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

        End Sub

        Public Sub DisplayPOReportData()
            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Invoice No., Invoice Date -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;PO No.&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("IIPONo")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & IIf(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt"), intDtFormat) = "", "PO Entry Date", "Buyer PO Date") & "&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & IIf(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt"), intDtFormat) = "", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("recAddDt"), intDtFormat), CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt"), intDtFormat)) & "</td>")
            Response.Write("</tr>")

            ' ---- Vendor, Customer -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("POType")) < 20, "Vendor", "Exporter") & "&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("POType")) < 20, Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;"), Replace(dtHdr.Rows(0).Item("CompanyName"), "'", "&#39;")) & "</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'>&nbsp;" & Replace(dtHdr.Rows(0).Item("CustomerName"), "'", "&#39;") & "</td>")
            Response.Write("</tr>")

            If Trim(strRptType) = "PISHEETGBSL" Then

                Response.Write("<tr>")

                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;PI No</td>")
                Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions' >&nbsp;" & Replace(dtHdr.Rows(0).Item("PINo"), "'", "&#39;") & "</td>")

                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom Bold'>&nbsp;PI Date&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom' >&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIDate")) & "</td>")
                Response.Write("</tr>")


                Response.Write("<tr>")

                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
                Response.Write("&nbsp;Partshipment")
                Response.Write("</td>")
                Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions' >")
                Response.Write("<select name='cboPartshipment' id='cboPartshipment' class='InputNoBorder Questions XXSmall' style='width:20%' >")
                Response.Write("<option selected value='0' " & IIf(dtHdr.Rows(0).Item("Partshipment") = "0", "selected", "") & ">Allowed</option>")
                Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("Partshipment") = "1", "selected", "") & " >Not Allowed</option>")
                Response.Write("</select>")
                Response.Write("</td>")

                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom Bold'>&nbsp;H.O. Date&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom' >")
                Response.Write(FrontObject.GetC1DateTextHTML("txtHODate", "hdHODate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HODate")), , Trim(strpRowID) <> "", False, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Designation&nbsp;</td>")
                Response.Write("<td  style='width:40%' class='BorderRight BorderBottom' Colspan='3'>")
                Response.Write("<input type='text' name='txtPIApprovedByDesignation' id='txtPIApprovedByDesignation' maxlength='50' class='InputNoBorder' style='width:80%' value='" & IIf(dtHdr.Rows(0).Item("PIApprovedByDesignation") = "", "Accounts Executive", Replace(dtHdr.Rows(0).Item("PIApprovedByDesignation"), "'", "&#39;")) & "'/>")
                Response.Write("</td>")
                Response.Write("</tr>")

                'Terms And Condition
                Response.Write("<tr class='GroupHead'>")
                Response.Write("<td colspan='4' nowrap  class='BorderRight BorderBottom'>&nbsp;PO Terms & Condition")
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<textarea name='txtRemarks' id='txtRemarks' onblur='javascript:CheckTextAreaLength(this,2000)' class='InputNoBorder'  style = 'width:100%' rows='10' cols='80'>")
                Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("POTnc")), "'", "&#39;") & " ")
                Response.Write("</textarea>")
                Response.Write("</td>")
                Response.Write("</tr>")


            ElseIf Trim(strRptType) = "POSHEETEXPO" Then

                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;Caption&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>&nbsp;")
                Response.Write("<input type='text' name='txtCaption' id='txtCaption' maxlength='50'class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("Caption"), "'", "&#39;") & "'/>")
                Response.Write("<td  style='width:10%' nowrap class='Bold BorderRight BorderBottom Questions'>&nbsp;Show Set Details&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom Questions'>")
                Response.Write("&nbsp;<input type='checkbox' id='chkPO' name='chkPO'" & IIf(Val(dtHdr.Rows(0).Item("ShowSetDetails")) = 1, "checked", "") & "/>")
                Response.Write("</td>")
                Response.Write("</tr>")

                If Trim(strRptType) = "POSHEETDTL" Or Trim(strRptType) = "POSHEETEXPO" Or Trim(strRptType) = "POSHEETDTL-ACB" Or Trim(strRptType) = "POSHEETDTLACUB-ACUB" And Trim(dtHdr.Rows(0).Item("POTnC")) = "" Then      ' Add PO Terms and Conditions for Print PO Sheet Detail - ACB on 11-Nov-2014 By Amit Tiwari

                    'Terms And Condition
                    Response.Write("<tr class='GroupHead'>")
                    Response.Write("<td colspan='4' nowrap  class='BorderRight BorderBottom'>&nbsp;PO Terms & Condition")
                    Response.Write("</td>")
                    Response.Write("</tr>")

                    Response.Write("<tr>")
                    Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
                    Response.Write("<textarea name='txtRemarks' id='txtRemarks' onblur='javascript:CheckTextAreaLength(this,2000)' class='InputNoBorder'  style = 'width:100%' rows='10' cols='80'>")
                    Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("POTnc")), "'", "&#39;") & " ")
                    Response.Write("</textarea>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                End If

            ElseIf Trim(strRptType).ToUpper() = "PURCHASECONTRACT" Then

                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
                Response.Write("&nbsp;Partial Shipment")
                Response.Write("</td>")
                Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions' >")
                Response.Write("<select name='cboPartshipment' id='cboPartshipment' class='InputNoBorder Questions XXSmall' style='width:20%' >")
                Response.Write("<option selected value='0' " & IIf(dtHdr.Rows(0).Item("Partshipment") = "0", "selected", "") & ">Allowed</option>")
                Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("Partshipment") = "1", "selected", "") & " >Not Allowed</option>")
                Response.Write("</select>")
                Response.Write("</td>")

                Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Transhipment&nbsp;</td>")
                Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<select name='cboTranshipment' id='cboTranshipment' class='InputNoBorder Questions XXSmall' style='width:20%' >")
                Response.Write("<option selected value='0' " & IIf(dtHdr.Rows(0).Item("Transhipment") = "0", "selected", "") & ">Allowed</option>")
                Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("Transhipment") = "1", "selected", "") & " >Not Allowed</option>")
                Response.Write("</select>")
                Response.Write("</td>")
                Response.Write("<tr>")


                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Name&nbsp;</td>")
                Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<input type='text' name='txtCaption' id='txtCaption' maxlength='50'class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("Caption"), "'", "&#39;") & "'/>")
                Response.Write("</td>")

                Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Title&nbsp;</td>")
                Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<input type='text' name='txtPIApprovedByDesignation' id='txtPIApprovedByDesignation' maxlength='50' class='InputNoBorder' style='width:80%' value='" & IIf(dtHdr.Rows(0).Item("PIApprovedByDesignation") = "", "Accounts Executive", Replace(dtHdr.Rows(0).Item("PIApprovedByDesignation"), "'", "&#39;")) & "'/>")
                Response.Write("</td>")
                Response.Write("<tr>")


                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
                Response.Write("&nbsp;Tolerance")
                Response.Write("</td>")
                Response.Write("<td style='width:40%' class='BorderRight BorderBottom Questions' Colspan='3' >")
                Response.Write("<input type='text' name='txtTolerance' id='txtTolerance' maxlength='200' class='InputNoBorder' style='width:80%' value='" & dtHdr.Rows(0).Item("PORemarks1") & "'/>")
                Response.Write("</td>")
                Response.Write("<tr>")
            ElseIf CommonFxn.GetValidationValue(79) > 0 Then

                Response.Write("<tr>")

                Response.Write("<td nowrap  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Show Set Details&nbsp;</td>")
                Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>")
                Response.Write("&nbsp;<input type='checkbox' id='chkPO' name='chkPO'" & IIf(Val(dtHdr.Rows(0).Item("ShowSetDetails")) = 1, "checked", "") & "/>")
                Response.Write("</td>")

                Response.Write("<td nowrap style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Ceritificate Of Origin Required&nbsp;</td>")
                Response.Write("<td   style='width:40%' class='BorderRight BorderBottom Questions'>")
                Response.Write("&nbsp;<input type='checkbox' id='chkCerOrg' name='chkCerOrg'" & IIf(Val(dtHdr.Rows(0).Item("CertificateOfOrigin")) = 1, "checked", "") & "/>")
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td nowrap  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Show Ship To&nbsp;</td>")
                Response.Write("<td colspan='3'  style='width:90%' class='BorderRight BorderBottom Questions'>")
                Response.Write("&nbsp;<input type='checkbox' id='chkShipTo' name='chkShipTo'" & IIf(Val(dtHdr.Rows(0).Item("ShowShipTo")) = 1, "checked", "") & "/>")
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<textarea name='txtRemarks' id='txtRemarks' onblur='javascript:CheckTextAreaLength(this,2000)' class='InputNoBorder'  style = 'width:100%' rows='3' cols='80'>")
                Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("PORemarks")), "'", "&#39;") & " ")
                Response.Write("</textarea>")
                Response.Write("</td>")
                Response.Write("</tr>")

                'Extra Description
                Response.Write("<tr class='GroupHead'>")
                Response.Write("<td colspan='4' nowrap  class='BorderRight BorderBottom'>&nbsp;Extra Description")
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
                Response.Write("<textarea name='txtRemarks1' id='txtRemarks1' onblur='javascript:CheckTextAreaLength(this,2000)' class='InputNoBorder'  style = 'width:100%' rows='3' cols='80'>")
                Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("PORemarks1")), "'", "&#39;") & " ")
                Response.Write("</textarea>")
                Response.Write("</td>")
                Response.Write("</tr>")
            Else
                Response.Write("<tr>")
                Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;Caption&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>&nbsp;")
                Response.Write("<input type='text' name='txtCaption' id='txtCaption' maxlength='50'class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("Caption"), "'", "&#39;") & "'/>")
                Response.Write("<td  style='width:10%' nowrap class='Bold BorderRight BorderBottom Questions'>&nbsp;Show Set Details&nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom Questions'>")
                Response.Write("&nbsp;<input type='checkbox' id='chkPO' name='chkPO'" & IIf(Val(dtHdr.Rows(0).Item("ShowSetDetails")) = 1, "checked", "") & "/>")
                Response.Write("</td>")
                Response.Write("</tr>")

                If Trim(strRptType) = "PISHEETGBSL" Or Trim(strRptType) = "PISheet" Or Trim(strRptType) = "POSHEETDTL-ACB" Or Trim(strRptType) = "POSHEETDTLACUB-ACUB" Then     ' Add condition for Print PO Sheet Detail - ACB on 11-Nov-2014 By Amit Tiwari

                    'Terms And Condition
                    Response.Write("<tr class='GroupHead'>")
                    Response.Write("<td colspan='4' nowrap  class='BorderRight BorderBottom'>&nbsp;PO Terms & Condition")
                    Response.Write("</td>")
                    Response.Write("</tr>")

                    Response.Write("<tr>")
                    Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
                    Response.Write("<textarea name='txtRemarks' id='txtRemarks' onblur='javascript:CheckTextAreaLength(this,2000)' class='InputNoBorder'  style = 'width:100%' rows='10' cols='80'>")
                    Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("POTnc")), "'", "&#39;") & " ")
                    Response.Write("</textarea>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                End If
            End If

            Response.Write("</table>")


        End Sub

        'Public Sub DisplayPOReportData()
        '    Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
        '    ' ---- Invoice No., Invoice Date -------------
        '    Response.Write("<tr>")
        '    Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;PO No.&nbsp;</td>")
        '    Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("IIPONo")) & "</td>")
        '    Response.Write("<td nowrap style='width:10%' class='Bold BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & IIf(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt"), intDtFormat) = "", "PO Entry Date", "Buyer PO Date") & "&nbsp;</td>")
        '    Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & IIf(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt"), intDtFormat) = "", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("recAddDt"), intDtFormat), CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt"), intDtFormat)) & "</td>")
        '    Response.Write("</tr>")

        '    ' ---- Vendor, Customer -----------------------------------------------
        '    Response.Write("<tr>")
        '    Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("POType")) < 20, "Vendor", "Exporter") & "&nbsp;</td>")
        '    Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("POType")) < 20, Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;"), Replace(dtHdr.Rows(0).Item("CompanyName"), "'", "&#39;")) & "</td>")
        '    Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Customer&nbsp;</td>")
        '    Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'>&nbsp;" & Replace(dtHdr.Rows(0).Item("CustomerName"), "'", "&#39;") & "</td>")
        '    Response.Write("</tr>")

        '    If Trim(strRptType) = "PISHEETGBSL" Then

        '        Response.Write("<tr>")

        '        Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;PI No</td>")
        '        Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions' >&nbsp;" & Replace(dtHdr.Rows(0).Item("PINo"), "'", "&#39;") & "</td>")

        '        Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom Bold'>&nbsp;PI Date&nbsp;</td>")
        '        Response.Write("<td  style='width:40%'class='BorderRight BorderBottom' >&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIDate")) & "</td>")
        '        Response.Write("</tr>")


        '        Response.Write("<tr>")

        '        Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
        '        Response.Write("&nbsp;Partshipment")
        '        Response.Write("</td>")
        '        Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions' >")
        '        Response.Write("<select name='cboPartshipment' id='cboPartshipment' class='InputNoBorder Questions XXSmall' style='width:20%' >")
        '        Response.Write("<option selected value='0' " & IIf(dtHdr.Rows(0).Item("Partshipment") = "0", "selected", "") & ">Allowed</option>")
        '        Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("Partshipment") = "1", "selected", "") & " >Not Allowed</option>")
        '        Response.Write("</select>")
        '        Response.Write("</td>")

        '        Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom Bold'>&nbsp;H.O. Date&nbsp;</td>")
        '        Response.Write("<td  style='width:40%'class='BorderRight BorderBottom' >")
        '        Response.Write(FrontObject.GetC1DateTextHTML("txtHODate", "hdHODate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HODate")), , Trim(strpRowID) <> "", False, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
        '        Response.Write("</td>")
        '        Response.Write("</tr>")

        '        Response.Write("<tr>")
        '        Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Designation&nbsp;</td>")
        '        Response.Write("<td  style='width:40%' class='BorderRight BorderBottom' Colspan='3'>")
        '        Response.Write("<input type='text' name='txtPIApprovedByDesignation' id='txtPIApprovedByDesignation' maxlength='50' class='InputNoBorder' style='width:80%' value='" & IIf(dtHdr.Rows(0).Item("PIApprovedByDesignation") = "", "Accounts Executive", Replace(dtHdr.Rows(0).Item("PIApprovedByDesignation"), "'", "&#39;")) & "'/>")
        '        Response.Write("</td>")
        '        Response.Write("</tr>")

        '        If Trim(strRptType) = "PISHEETGBSL" Or Trim(strRptType) = "PISheet" Or Trim(strRptType) = "POSHEETDTL-ACB" Or Trim(strRptType) = "POSHEETDTLACUB-ACUB" Then     ' Add condition for Print PO Sheet Detail - ACB on 11-Nov-2014 By Amit Tiwari

        '            'Terms And Condition
        '            Response.Write("<tr class='GroupHead'>")
        '            Response.Write("<td colspan='4' nowrap  class='BorderRight BorderBottom'>&nbsp;PO Terms & Condition")
        '            Response.Write("</td>")
        '            Response.Write("</tr>")

        '            Response.Write("<tr>")
        '            Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
        '            Response.Write("<textarea name='txtRemarks' id='txtRemarks' onblur='javascript:CheckTextAreaLength(this,2000)' class='InputNoBorder'  style = 'width:100%' rows='10' cols='80'>")
        '            Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("POTnc")), "'", "&#39;") & " ")
        '            Response.Write("</textarea>")
        '            Response.Write("</td>")
        '            Response.Write("</tr>")
        '        End If

        '    ElseIf Trim(strRptType).ToUpper() = "PURCHASECONTRACT" Then

        '        Response.Write("<tr>")
        '        Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
        '        Response.Write("&nbsp;Partial Shipment")
        '        Response.Write("</td>")
        '        Response.Write("<td style='width:40%'class='BorderRight BorderBottom Questions' >")
        '        Response.Write("<select name='cboPartshipment' id='cboPartshipment' class='InputNoBorder Questions XXSmall' style='width:20%' >")
        '        Response.Write("<option selected value='0' " & IIf(dtHdr.Rows(0).Item("Partshipment") = "0", "selected", "") & ">Allowed</option>")
        '        Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("Partshipment") = "1", "selected", "") & " >Not Allowed</option>")
        '        Response.Write("</select>")
        '        Response.Write("</td>")

        '        Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Transhipment&nbsp;</td>")
        '        Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
        '        Response.Write("<select name='cboTranshipment' id='cboTranshipment' class='InputNoBorder Questions XXSmall' style='width:20%' >")
        '        Response.Write("<option selected value='0' " & IIf(dtHdr.Rows(0).Item("Transhipment") = "0", "selected", "") & ">Allowed</option>")
        '        Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("Transhipment") = "1", "selected", "") & " >Not Allowed</option>")
        '        Response.Write("</select>")
        '        Response.Write("</td>")
        '        Response.Write("<tr>")


        '        Response.Write("<tr>")
        '        Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Name&nbsp;</td>")
        '        Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
        '        Response.Write("<input type='text' name='txtCaption' id='txtCaption' maxlength='50'class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("Caption"), "'", "&#39;") & "'/>")
        '        Response.Write("</td>")

        '        Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom Bold'>&nbsp;Title&nbsp;</td>")
        '        Response.Write("<td  style='width:40%' class='BorderRight BorderBottom'>")
        '        Response.Write("<input type='text' name='txtPIApprovedByDesignation' id='txtPIApprovedByDesignation' maxlength='50' class='InputNoBorder' style='width:80%' value='" & IIf(dtHdr.Rows(0).Item("PIApprovedByDesignation") = "", "Accounts Executive", Replace(dtHdr.Rows(0).Item("PIApprovedByDesignation"), "'", "&#39;")) & "'/>")
        '        Response.Write("</td>")
        '        Response.Write("<tr>")


        '        Response.Write("<tr>")
        '        Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>")
        '        Response.Write("&nbsp;Tolerance")
        '        Response.Write("</td>")
        '        Response.Write("<td style='width:40%' class='BorderRight BorderBottom Questions' Colspan='3' >")
        '        Response.Write("<input type='text' name='txtTolerance' id='txtTolerance' maxlength='200' class='InputNoBorder' style='width:80%' value='" & dtHdr.Rows(0).Item("PORemarks1") & "'/>")
        '        Response.Write("</td>")
        '        Response.Write("<tr>")
        '    ElseIf CommonFxn.GetValidationValue(79) > 0 Then

        '        Response.Write("<tr>")

        '        Response.Write("<td nowrap  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Show Set Details&nbsp;</td>")
        '        Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>")
        '        Response.Write("&nbsp;<input type='checkbox' id='chkPO' name='chkPO'" & IIf(Val(dtHdr.Rows(0).Item("ShowSetDetails")) = 1, "checked", "") & "/>")
        '        Response.Write("</td>")

        '        Response.Write("<td nowrap style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Ceritificate Of Origin Required&nbsp;</td>")
        '        Response.Write("<td   style='width:40%' class='BorderRight BorderBottom Questions'>")
        '        Response.Write("&nbsp;<input type='checkbox' id='chkCerOrg' name='chkCerOrg'" & IIf(Val(dtHdr.Rows(0).Item("CertificateOfOrigin")) = 1, "checked", "") & "/>")
        '        Response.Write("</td>")
        '        Response.Write("</tr>")

        '        Response.Write("<tr>")
        '        Response.Write("<td nowrap  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Show Ship To&nbsp;</td>")
        '        Response.Write("<td colspan='3'  style='width:90%' class='BorderRight BorderBottom Questions'>")
        '        Response.Write("&nbsp;<input type='checkbox' id='chkShipTo' name='chkShipTo'" & IIf(Val(dtHdr.Rows(0).Item("ShowShipTo")) = 1, "checked", "") & "/>")
        '        Response.Write("</td>")
        '        Response.Write("</tr>")

        '        Response.Write("<tr>")
        '        Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
        '        Response.Write("<textarea name='txtRemarks' id='txtRemarks' onblur='javascript:CheckTextAreaLength(this,2000)' class='InputNoBorder'  style = 'width:100%' rows='3' cols='80'>")
        '        Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("PORemarks")), "'", "&#39;") & " ")
        '        Response.Write("</textarea>")
        '        Response.Write("</td>")
        '        Response.Write("</tr>")

        '        'Extra Description
        '        Response.Write("<tr class='GroupHead'>")
        '        Response.Write("<td colspan='4' nowrap  class='BorderRight BorderBottom'>&nbsp;Extra Description")
        '        Response.Write("</td>")
        '        Response.Write("</tr>")

        '        Response.Write("<tr>")
        '        Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
        '        Response.Write("<textarea name='txtRemarks1' id='txtRemarks1' onblur='javascript:CheckTextAreaLength(this,2000)' class='InputNoBorder'  style = 'width:100%' rows='3' cols='80'>")
        '        Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("PORemarks1")), "'", "&#39;") & " ")
        '        Response.Write("</textarea>")
        '        Response.Write("</td>")
        '        Response.Write("</tr>")
        '    Else
        '        Response.Write("<tr>")
        '        Response.Write("<td nowrap style='width:10%'class='BorderRight BorderLeft BorderBottom Questions Bold'>&nbsp;Caption&nbsp;</td>")
        '        Response.Write("<td  style='width:40%'class='BorderRight BorderBottom'>&nbsp;")
        '        Response.Write("<input type='text' name='txtCaption' id='txtCaption' maxlength='50'class='InputNoBorder' style='width:80%' value='" & Replace(dtHdr.Rows(0).Item("Caption"), "'", "&#39;") & "'/>")
        '        Response.Write("<td  style='width:10%' nowrap class='Bold BorderRight BorderBottom Questions'>&nbsp;Show Set Details&nbsp;</td>")
        '        Response.Write("<td  style='width:40%'class='BorderRight BorderBottom Questions'>")
        '        Response.Write("&nbsp;<input type='checkbox' id='chkPO' name='chkPO'" & IIf(Val(dtHdr.Rows(0).Item("ShowSetDetails")) = 1, "checked", "") & "/>")
        '        Response.Write("</td>")
        '        Response.Write("</tr>")

        '        If Trim(strRptType) = "PISHEETGBSL" Or Trim(strRptType) = "PISheet" Or Trim(strRptType) = "POSHEETDTL-ACB" Or Trim(strRptType) = "POSHEETDTLACUB-ACUB" Then     ' Add condition for Print PO Sheet Detail - ACB on 11-Nov-2014 By Amit Tiwari

        '            'Terms And Condition
        '            Response.Write("<tr class='GroupHead'>")
        '            Response.Write("<td colspan='4' nowrap  class='BorderRight BorderBottom'>&nbsp;PO Terms & Condition")
        '            Response.Write("</td>")
        '            Response.Write("</tr>")

        '            Response.Write("<tr>")
        '            Response.Write("<td colspan='4' nowrap style='width:40%' class='BorderRight BorderBottom'>")
        '            Response.Write("<textarea name='txtRemarks' id='txtRemarks' onblur='javascript:CheckTextAreaLength(this,2000)' class='InputNoBorder'  style = 'width:100%' rows='10' cols='80'>")
        '            Response.Write(" " & Replace(Trim(dtHdr.Rows(0).Item("POTnc")), "'", "&#39;") & " ")
        '            Response.Write("</textarea>")
        '            Response.Write("</td>")
        '            Response.Write("</tr>")
        '        End If
        '    End If

        '    Response.Write("</table>")


        'End Sub

        ' Display Vendor PO Report Data By Amit Tiwari On 22-Oct-2014
        Public Sub DisplayVPOReportData()
            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Material No., Material Entry Date -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("VPOType")) = 1, "SPO No.", IIf(Val(dtHdr.Rows(0).Item("VPOType")) = 11, "PRO No.", IIf(Val(dtHdr.Rows(0).Item("VPOType")) = 31, "JWO No.", "IWO No."))) & "&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("IIVPONo")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("VPOType")) = 1, "SPO Date", IIf(Val(dtHdr.Rows(0).Item("VPOType")) = 11, "PRO Date", IIf(Val(dtHdr.Rows(0).Item("VPOType")) = 31, "JWO Date", "IWO Date"))) & "&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("VPODate")) & "</td>")
            Response.Write("</tr>")

            ' ---- Supplier/Processor/Jobworker/Internal Jobworker, Company -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("VPOType")) = 1, "Supplier", IIf(Val(dtHdr.Rows(0).Item("VPOType")) = 11, "Processor", IIf(Val(dtHdr.Rows(0).Item("VPOType")) = 31, "Jobworker", "Internal Jobworker"))) & "&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Replace(dtHdr.Rows(0).Item("Vendor"), "'", "&#39;") & "&nbsp;</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Company&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'>&nbsp;" & Replace(dtHdr.Rows(0).Item("CompanyName"), "'", "&#39;") & "</td>")
            Response.Write("</tr>")

            ' ---- Delivery Place, Delivery Date -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Delivery Place&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("DPlace")) & "&nbsp;</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Delivery Date&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("DelvDate")) & "</td>")
            Response.Write("</tr>")

            Response.Write("</table>")


        End Sub

        ' Display PO MRP Report Data By Amit Tiwari On 20-Nov-2014
        Public Sub DisplayPOMRPReportData()
            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Customer Name, Vendor Name -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Replace(dtHdr.Rows(0).Item("CustomerName"), "'", "&#39;") & "</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight  BorderTop BorderBottom Questions'>&nbsp;Vendor&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "</td>")
            Response.Write("</tr>")

            ' ---- Buyer PO No., Buyer PO Date -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Buyer PO No.&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("BuyerPONo")) & "&nbsp;</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Buyer PO Date&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & _
                           IIf(IsDBNull(dtHdr.Rows(0).Item("BuyerPODt")), "", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt"), intDtFormat, True, False)) & "&nbsp;</td>")
            Response.Write("</tr>")

            ' ---- Temp PO No., Receipt Date -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Temp PO No.&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("IIPONo")) & "&nbsp;</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Receipt Date&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("ReciptDate")) & "</td>")
            Response.Write("</tr>")

            ' ---- Item Description, Item Qty -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Item Description&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("ItemDescr")) & "&nbsp;</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Item Qty&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("OverageQty")) & "</td>")
            Response.Write("</tr>")

            Response.Write("</table>")


        End Sub

        Private Function GetPOReportData() As Boolean
            Dim blnHdrDirty As Boolean
            Dim chkValue As Integer
            chkValue = 0
            If Trim(strRptType).ToUpper() = "PURCHASECONTRACT" Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PIApprovedByDesignation", Trim(Request("txtPIApprovedByDesignation")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Partshipment", Val(Request("cboPartshipment")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Transhipment", Val(Request("cboTranshipment")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Caption", Trim(Request("txtCaption")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PORemarks1", Trim(Request("txtTolerance")), blnHdrDirty)
            End If

            If CommonFxn.GetValidationValue(79) > 0 Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShowSetDetails", IIf(Request("chkPO") = "on", 1, 0), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CertificateOfOrigin", IIf(Request("chkCerOrg") = "on", 1, 0), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShowShipTo", IIf(Request("chkShipTo") = "on", 1, 0), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PORemarks", Trim(Request("txtRemarks")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PORemarks1", Trim(Request("txtRemarks1")), blnHdrDirty)
            Else
                If Request("chkPO") = "on" Then chkValue = 1
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShowSetDetails", IIf(Request("chkPO") = "on", 1, 0), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Caption", Trim(Request("txtCaption")), blnHdrDirty)
                If Trim(strRptType) = "PISHEETGBSL" Or Trim(strRptType) = "PISheet" Or Trim(strRptType) = "POSHEETDTL-ACB" Or Trim(strRptType) = "POSHEETDTLACUB-ACUB" Then     ' Add condition for Print PO Sheet Detail - ACB on 11-Nov-2014 By Amit Tiwari
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PoTnC", Trim(Request("txtRemarks")), blnHdrDirty)
                End If
            End If
            If Trim(strRptType) = "PISheetDtl" Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PIApprovedByDesignation", Trim(Request("txtPIApprovedByDesignation")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "HODate", Trim(Request("txtHODate")), blnHdrDirty, "D")
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Partshipment", Val(Request("cboPartshipment")), blnHdrDirty)
            End If
            If Trim(strRptType) = "PISHEETGBSL" Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PIApprovedByDesignation", Trim(Request("txtPIApprovedByDesignation")), blnHdrDirty)
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "HODate", Trim(Request("txtHODate")), blnHdrDirty, "D")
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Partshipment", Val(Request("cboPartshipment")), blnHdrDirty)
            End If

            Return blnHdrDirty
        End Function
        Private Function SavePOReportData() As Boolean
            Dim strSQL As String
            strSQL = " Update POhdr Set " & _
                  " ShowSetDetails =" & Val(dtHdr.Rows(0).Item("ShowSetDetails")) & ", "

            If Trim(strRptType).ToUpper() = "PURCHASECONTRACT" Then
                strSQL &= "PIApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")), "'", "''") & "'") & ", " & _
                    " Partshipment = " & dtHdr.Rows(0).Item("Partshipment") & ", Transhipment = " & dtHdr.Rows(0).Item("Transhipment") & ", PORemarks1 = '" & Trim(dtHdr.Rows(0).Item("PORemarks1")) & "'" & ","
            End If

            If CommonFxn.GetValidationValue(79) < 1 Then
                If Trim(strRptType) <> "POSHEETEXPO" Then
                    strSQL &= " Caption ='" & Replace(Trim(dtHdr.Rows(0).Item("Caption")), "'", "''") & "'," & _
                        " POTnc ='" & IIf((strRptType <> "PISHEETGBSL" Or strRptType <> "POSHEETEXPO" Or strRptType <> "POSHEETDTL-ACB" Or strRptType <> "POSHEETDTLACUB-ACUB") And strRptType <> "PISheet", "", Trim(dtHdr.Rows(0).Item("PoTnc"))) & "' "      ' Add Conditions for Print PO Sheet Detail - ACB on 11-Nov-2014 By Amit Tiwari
                Else
                    strSQL &= " Caption ='" & Replace(Trim(dtHdr.Rows(0).Item("Caption")), "'", "''") & "'," & _
                       "POTnc = '" & Trim(dtHdr.Rows(0).Item("PoTnc")) & "'"      ' Add Conditions for Print PO Sheet Detail - ACB on 11-Nov-2014 By Amit Tiwari
                End If

            Else
                strSQL &= " CertificateOrOriginReq =" & Val(dtHdr.Rows(0).Item("CertificateOfOrigin")) & ", " & _
                    " ShowShipto =" & Val(dtHdr.Rows(0).Item("ShowShipto")) & " ," & _
                    " PORemarks='" & Replace(Trim(dtHdr.Rows(0).Item("PORemarks")), "'", "''") & "', " & _
                    " PORemarks1='" & Replace(Trim(dtHdr.Rows(0).Item("PORemarks1")), "'", "''") & "' "
            End If
            If Trim(strRptType) = "PISheetDtl" Then
                strSQL &= ", PIApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")), "'", "''") & "'") & ", " & _
                    " HODate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HODate"), intDtFormat), intDtFormat) & ", " & _
                    " Partshipment = " & dtHdr.Rows(0).Item("Partshipment") & ""
            End If

            If Trim(strRptType) = "PISHEETGBSL" Then
                strSQL &= ", PIApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")), "'", "''") & "'") & ", " & _
                    " HODate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HODate"), intDtFormat), intDtFormat) & ", " & _
                    " Partshipment = " & dtHdr.Rows(0).Item("Partshipment") & ""
            End If

            If Trim(strRptType) = "POSHEETEXPO" Then
                strSQL &= ", PIApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")), "'", "''") & "'") & ", " & _
                    " HODate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HODate"), intDtFormat), intDtFormat) & ", " & _
                     " Partshipment = " & dtHdr.Rows(0).Item("Partshipment") & ""
            End If

            strSQL &= " Where pRowID='" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
            Return True
        End Function
        'Private Function SavePOReportData() As Boolean
        '    Dim strSQL As String
        '    strSQL = " Update POhdr Set " & _
        '          " ShowSetDetails =" & Val(dtHdr.Rows(0).Item("ShowSetDetails")) & ", "

        '    If Trim(strRptType).ToUpper() = "PURCHASECONTRACT" Then
        '        strSQL &= "PIApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")), "'", "''") & "'") & ", " & _
        '            " Partshipment = " & dtHdr.Rows(0).Item("Partshipment") & ", Transhipment = " & dtHdr.Rows(0).Item("Transhipment") & ", PORemarks1 = '" & Trim(dtHdr.Rows(0).Item("PORemarks1")) & "'" & ","
        '    End If

        '    If CommonFxn.GetValidationValue(79) < 1 Then
        '        strSQL &= " Caption ='" & Replace(Trim(dtHdr.Rows(0).Item("Caption")), "'", "''") & "'," & _
        '                " POTnc ='" & IIf((strRptType <> "PISHEETGBSL" Or strRptType <> "POSHEETDTL-ACB" Or strRptType <> "POSHEETDTLACUB-ACUB") And strRptType <> "PISheet", "", Trim(dtHdr.Rows(0).Item("PoTnc"))) & "' "      ' Add Conditions for Print PO Sheet Detail - ACB on 11-Nov-2014 By Amit Tiwari
        '    Else
        '        strSQL &= " CertificateOrOriginReq =" & Val(dtHdr.Rows(0).Item("CertificateOfOrigin")) & ", " & _
        '            " ShowShipto =" & Val(dtHdr.Rows(0).Item("ShowShipto")) & " ," & _
        '            " PORemarks='" & Replace(Trim(dtHdr.Rows(0).Item("PORemarks")), "'", "''") & "', " & _
        '            " PORemarks1='" & Replace(Trim(dtHdr.Rows(0).Item("PORemarks1")), "'", "''") & "' "
        '    End If
        '    If Trim(strRptType) = "PISheetDtl" Then
        '        strSQL &= ", PIApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")), "'", "''") & "'") & ", " & _
        '            " HODate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HODate"), intDtFormat), intDtFormat) & ", " & _
        '            " Partshipment = " & dtHdr.Rows(0).Item("Partshipment") & ""
        '    End If

        '    If Trim(strRptType) = "PISHEETGBSL" Then
        '        strSQL &= ", PIApprovedByDesignation =" & IIf(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("PIApprovedByDesignation")), "'", "''") & "'") & ", " & _
        '            " HODate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HODate"), intDtFormat), intDtFormat) & ", " & _
        '            " Partshipment = " & dtHdr.Rows(0).Item("Partshipment") & ""
        '    End If

        '    strSQL &= " Where pRowID='" & Trim(strpRowID) & "' "
        '    If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
        '    Return True
        'End Function



        'EXPO

        Private Sub LoadPOReportDataEXPO()
            Dim strQry As String
            Dim strPOTypeDescr As String

            strPOTypeDescr = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")

            ' -- Load Invoice Header -----------------------------------------------
            strQry = "Select POHdr.pRowID, POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.IIPONO, POHdr.BuyerPODt,POHdr.recAddDt, POHdr.Status,ISNULL(POHdr.POType,0) as POType," & _
                " ISNULL(POHdr.VendorID,'') As VendorID,ISNULL(POHdr.CompanyID,'') As CompanyID,ISNULL(POHdr.CustomerID,'') As CustomerID," & _
                " VendorName = (Case ISNULL(gdVendor.Name,'') When '' Then ISNULL(gdVendor.DisplayName,'') Else ISNULL(gdVendor.Name,'') End), " & _
                " CompanyName = (Case ISNULL(gdCompany.Name,'') When '' Then ISNULL(gdCompany.DisplayName,'') Else ISNULL(gdCompany.Name,'') End), " & _
                " CustomerName = (Case ISNULL(gdCustomer.Name,'') When '' Then ISNULL(gdCustomer.DisplayName,'') Else ISNULL(gdCustomer.Name,'') End), " & _
                " /* ------ Values ---------------------------*/ " & _
                " ISNULL(POHdr.CurrencyID , '') As CurrencyID, " & _
                " Case GenCurr.Abbrv  When '' Then GenCurr.MainDescr Else GenCurr.Abbrv End As Currency, " & _
                "/* ------ Misc -----------------------------*/  " & _
                " ISNULL(LogUM.UserName,'') As LoginUserName, " & _
                " PoHdr.Caption As  Caption," & _
                " POHdr.ShowSetDetails,ISNULL(POHdr.CertificateOrOriginReq,0) As CertificateOfOrigin," & _
                " ISNULL(ShowShipTo,0) as ShowShipTo, PORemarks, PORemarks1, POTnC, " & _
                " ISNULL(POHdr.PINo,'') As PINo, POHdr.PIDate, " & _
                " ISNULL(POHdr.PIApprovedByDesignation,'') As PIApprovedByDesignation, POHdr.HODate, " & _
                " ISNULL(POHdr.Partshipment, 0) As Partshipment, ISNULL(POHdr.Transhipment, 0) As Transhipment " & _
                " " & _
                " From POHdr POHdr  " & _
                " Left Join AssoHeader gdVendor on gdVendor.pRowID = POHdr.VendorID  " & _
                " Left Join AssoHeader gdCompany on gdCompany.pRowID = POHdr.CompanyID  " & _
                " Left Join AssoHeader gdCustomer on gdCustomer.pRowID = POHdr.CustomerID  " & _
                " Left Join UserMaster LogUM On LogUM.pUserID ='" & Trim(CommonFxn.User.ID) & "' " & _
                " Left Join GenMst GenCurr on GenCurr.pGenRowID=POHdr.CurrencyID and GenCurr.GenID = '180' And GenCurr.recEnable = 1  " & _
                " Where POHdr.pRowID = '" & Trim(strpRowID) & "'"

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

            ' Written by Ashish Junior to Set Caption on Basis of POType and  in Case of Performa Invoice For Multitech
            If dtHdr.Rows.Count <> 0 Then
                If Trim(dtHdr.Rows(0).Item("Caption")) = "" Then
                    If InStr("__PISheet__PISheetDtl__", "__" & Trim(strRptType) & "__") > 0 Then
                        dtHdr.Rows(0).Item("Caption") = "Performa Invoice"
                    Else
                        dtHdr.Rows(0).Item("Caption") = CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtHdr.Rows(0).Item("PoType")) > 50, "76~31~01", "76~21~01"))
                    End If
                End If
            End If
            If Trim(dtHdr.Rows(0).Item("POTnC")) = "" Then      ' Add PO Terms and Conditions for Print PO Sheet Detail - ACB on 11-Nov-2014 By Amit Tiwari
                Dim strvalue As String
                strvalue = ""
                strvalue = " * KINDLY CONFIRM ACCEPTANCE OF THIS PO PER RETURN FAX WITH DULY SIGNED AND STAMPED COPY. " & Chr(13) & _
                           " * IF ABOVE COPIES ARE NOT CONFIRMED WITHIN 48HRS.VENDOR WILL BE RESPONSIBLE FOR DELAYS AND OTHER CIRCUMTANCES." & Chr(13) & _
                           " * VOLUME DETAILS AND DELIVERY DATES FOR PRODUCTION SAMPLE APPROVAL SHOULD BE PROVIDED WITHIN ONE WEEK FROM THE DATE OF ORDER ISSUED." & Chr(13) & _
                           " * ALL ITEMS NEEDS TO BE PACKAGED SAFELY AND SHOULD PASS DROP TEST. " & Chr(13) & _
                           " * PACKAGING MATERIAL INCLUDING TAGS ETC WHEREEVER REQUIRED ARE INCLUDED IN THE COST IF NOT PLEASE CONFIRM WITHIN 48 HRS." & Chr(13) & _
                           " * DISCUSSIONS RELATED TO EXTENSIONS AND APPROVALS ON PRODUCTION SAMPLES ARE COMPLETELY AT BUYERS DISCREATION.CANCELLATION AT VENDORS END AFTER ORDER ACCEPTANCE IS NOT ALLOWED. " & Chr(13) & _
                           " * DELAY IN ORDERS FROM COMMITTED DATE CAN RESULT IN SHIPPING OF GOODS AT VENDORS EXPENSE." & Chr(13)
                dtHdr.Rows(0).Item("POTnc") = Trim(strvalue)
            End If
        End Sub

#End Region

#Region " PI Related "
        Private Sub LoadPIReportData()
            Dim strQry As String
            Dim strPOTypeDescr As String

            strPOTypeDescr = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")

            ' -- Load Invoice Header -----------------------------------------------
            strQry = "Select POHdr.pRowID, POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.IIPONO, POHdr.BuyerPODt,POHdr.recAddDt, POHdr.Status,ISNULL(POHdr.POType,0) as POType," & _
                " ISNULL(POHdr.VendorID,'') As VendorID,ISNULL(POHdr.CompanyID,'') As CompanyID,ISNULL(POHdr.CustomerID,'') As CustomerID," & _
                " VendorName = (Case ISNULL(gdVendor.Name,'') When '' Then ISNULL(gdVendor.DisplayName,'') Else ISNULL(gdVendor.Name,'') End), " & _
                " CompanyName = (Case ISNULL(gdCompany.Name,'') When '' Then ISNULL(gdCompany.DisplayName,'') Else ISNULL(gdCompany.Name,'') End), " & _
                " CustomerName = (Case ISNULL(gdCustomer.Name,'') When '' Then ISNULL(gdCustomer.DisplayName,'') Else ISNULL(gdCustomer.Name,'') End), " & _
                " " & _
                " POHdr.POVerifiedON, POHdr.PIReceivedON, POHdr.PIHdrID AS PIHdrID, ISNULL(POHdr.PINO,'') AS PINO, POHdr.PIDate, POHdr.PIModifiedON, POHdr.PISentON, " & _
                " /* ------ Values ---------------------------*/ " & _
                " ISNULL(POHdr.CurrencyID , '') As CurrencyID, " & _
                " Case GenCurr.Abbrv  When '' Then GenCurr.MainDescr Else GenCurr.Abbrv End As Currency, " & _
                "/* ------ Misc -----------------------------*/  " & _
                " ISNULL(LogUM.UserName,'') As LoginUserName " & _
                " From POHdr POHdr  " & _
                " Left Join AssoHeader gdVendor on gdVendor.pRowID = POHdr.VendorID  " & _
                " Left Join AssoHeader gdCompany on gdCompany.pRowID = POHdr.CompanyID  " & _
                " Left Join AssoHeader gdCustomer on gdCustomer.pRowID = POHdr.CustomerID  " & _
                " Left Join UserMaster LogUM On LogUM.pUserID ='" & Trim(CommonFxn.User.ID) & "' " & _
                " Left Join GenMst GenCurr on GenCurr.pGenRowID=POHdr.CurrencyID and GenCurr.GenID = '180' And GenCurr.recEnable = 1  " & _
                " Where POHdr.PIHdrId = '" & Trim(strpRowID) & "'"

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

        End Sub
        Public Sub DisplayPIReportData()
            Dim strValue, strCaptionConfigPrefix As String

            strCaptionConfigPrefix = "76~21~"

            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- PI No., PI Date -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop questext Bold'>&nbsp;PI No.&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom questext'>&nbsp;" & Trim(dtHdr.Rows(0).Item("PINO")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight  BorderTop BorderBottom questext'>&nbsp;PI Received&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom questext'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIReceivedON"), intDtFormat) & "</td>")
            Response.Write("</tr>")

            ' ---- Vendor, Customer -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom questext'>&nbsp;Vendor&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom questext'>&nbsp;" & Replace(dtHdr.Rows(0).Item("VendorName"), "'", "&#39;") & "</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom questext'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom questext'>&nbsp;" & Replace(dtHdr.Rows(0).Item("CustomerName"), "'", "&#39;") & "</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' nowrap class='Bold BorderLeft BorderRight BorderBottom questext'>&nbsp;Delivery Date&nbsp;</td>")
            Response.Write("<td  style='width:40%'class='BorderRight BorderBottom questext'>")
            strValue = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~0" & _
               "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~1" & _
               "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~2" & _
               "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~3" & _
               "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~4" & _
               "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~5"
            Response.Write(FrontObject.BuildHTMLCombo(strValue, "cboDateType", 0, "", 0, , "98%", "questext"))
            Response.Write("</td>")

            Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom questext Bold'>&nbsp;More Info&nbsp;</td>")
            Response.Write("<td style='width:40%'class='BorderRight BorderBottom questext' valign='top'>")
            Response.Write("&nbsp;<input type='checkbox' id='chkPO' name='chkPO' />&nbsp;PO No.")
            Response.Write("&nbsp;<input type='checkbox' id='chkOrder' name='chkOrder' />&nbsp;Order Sheet No.")
            Response.Write("&nbsp;<input type='checkbox' id='chkDivision' name='chkDivision' />&nbsp;Department")
            Response.Write("&nbsp;<input type='checkbox' id='chkBuyer' name='chkBuyer' />&nbsp;Buyer")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")


        End Sub
#End Region

#Region " Inspection Related "
        Private Sub LoadInspectionData()
            Dim strQry As String
            Dim strPOTypeDescr As String

            strPOTypeDescr = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")

            ' -- Load Invoice Header -----------------------------------------------
            strQry = " Select QRHdr.pRowID,QRHdr.InspectionDt, " & _
                " ISNULL(QRHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(QRHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(QRHdr.InspectorID, '') as InspectorID, ISNULL(sdQR.UserName,'') as Inspector, " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity, " & _
                " QRHdr.RptType, QRHdr.DefectListType,RptFormat,RptDefectFormat  " & _
                " From QRFeedbackhdr QRHdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId  " & _
                " Where QRHdr.pRowID = '" & Trim(strpRowID) & "'"

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

        End Sub
        Public Sub DisplayInspectionData()
            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Inspection No., Inspection Date -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Inspection No.&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("pRowID")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight  BorderTop BorderBottom Questions'>&nbsp;Inspection Date&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt"), intDtFormat) & "</td>")
            Response.Write("</tr>")

            ' ---- Vendor, Customer -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Vendor&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Replace(dtHdr.Rows(0).Item("Vendor"), "'", "&#39;") & "</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'&nbsp;>" & Replace(dtHdr.Rows(0).Item("Customer"), "'", "&#39;") & "</td>")
            Response.Write("</tr>")
            ' ---- Inspector, Activity -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Inspector&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Replace(dtHdr.Rows(0).Item("Inspector"), "'", "&#39;") & "</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Activity&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'&nbsp;>" & Replace(dtHdr.Rows(0).Item("Activity"), "'", "&#39;") & "</td>")
            Response.Write("</tr>")
            '---------------Report Format and Defect Descrption --------------------
            If Trim(strRptType) = "INSPREP_JnJ1" Then
                Response.Write("<tr>")
                Response.Write("<td  style='width:10%' nowrap class='Bold BorderRight BorderBottom Questions'>&nbsp;Report Format &nbsp;</td>")
                Response.Write("<td  style='width:40%'class='BorderRight BorderBottom Questions'>")
                Response.Write("<select name='cboFormatType' id='cboFormatType' class='InputNoBorder Questions XXSmall' style='width:100%' >")
                Response.Write("<option selected value='0' " & IIf(dtHdr.Rows(0).Item("RptFormat") = "0", "selected", "") & ">Portait</option>")
                Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("RptFormat") = "1", "selected", "") & " >Landscape</option>")
                Response.Write("</select>")
                Response.Write("</td>")
                If Val(dtHdr.Rows(0).Item("DefectListType")) = 1 Then
                    Response.Write("<td  style='width:10%' nowrap class='Bold BorderRight BorderBottom Questions'>&nbsp;Defect description to be printed &nbsp;</td>")
                    Response.Write("<td  style='width:40%'class='BorderRight BorderBottom Questions'>")
                    Response.Write("<select name='cboDefectDescr' id='cboDefectDescr' class='InputNoBorder Questions XXSmall' style='width:100%' >")
                    Response.Write("<option selected value='0' " & IIf(dtHdr.Rows(0).Item("RptDefectFormat") = "0", "selected", "") & ">Descriptive</option>")
                    Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("RptDefectFormat") = "1", "selected", "") & " >Subjective</option>")
                    Response.Write("</select>")
                    Response.Write("</td>")
                End If

                Response.Write("</tr>")
            End If

            '-----------------------------------------------------------------------
            '---------------Checkbox------------------------------------------------
            If Trim(strRptType) <> "INSPREP_JnJ2" Then
                Response.Write("<tr>")
                Response.Write("<td  style='width:10%' nowrap class='Bold BorderRight BorderBottom Questions'>&nbsp;Inspection Report&nbsp;</td>")
                Response.Write("<td  style='width:20%'class='BorderRight BorderBottom Questions'>")
                Response.Write("<select name='cboType' id='cboType' class='InputNoBorder Questions XXSmall' style='width:100%' >")
                Response.Write("<option selected value='0' " & IIf(dtHdr.Rows(0).Item("RptType") = "0", "selected", "") & ">Both</option>")
                Response.Write("<option value='1' " & IIf(dtHdr.Rows(0).Item("RptType") = "1", "selected", "") & " >Only Inspection</option>")
                Response.Write("<option value='2' " & IIf(dtHdr.Rows(0).Item("RptType") = "2", "selected", "") & ">Only DefectCheckList</option>")
                Response.Write("</select>")
                Response.Write("</td>")
                Response.Write("<td  colspan='2' nowrap class='BorderBottom Questions'>&nbsp;</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")


        End Sub
#Region "Get Data"
        Private Function GetInspectionData() As Boolean
            Dim blnHdrDirty As Boolean
            blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RptType", Val(Request("cbotype")), blnHdrDirty)
            If Trim(strRptType) = "INSPREP_JnJ1" Then
                blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RptFormat", Val(Request("cboFormatType")), blnHdrDirty)
                If Val(dtHdr.Rows(0).Item("DefectListType")) = 1 Then
                    blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RptDefectFormat", Val(Request("cboDefectDescr")), blnHdrDirty)
                End If
            End If
            Return blnHdrDirty
        End Function
#End Region
#Region "Save Data"
        Private Function SaveInspectionData() As Boolean
            Dim strSQL As String
            strSQL = " Update QRFeedBackHdr Set RptType =" & Val(dtHdr.Rows(0).Item("RptType")) & ""
            If Trim(strRptType) = "INSPREP_JnJ1" Then
                strSQL &= " ,RptFormat = " & Val(dtHdr.Rows(0).Item("RptFormat")) & " "
                If Val(dtHdr.Rows(0).Item("DefectListType")) = 1 Then
                    strSQL &= ",RptDefectFormat=" & Val(dtHdr.Rows(0).Item("RptDefectFormat")) & " "
                End If
            End If
            strSQL &= " Where pRowID='" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
            Return True
        End Function
#End Region



#End Region

#Region " Sample Invoice Related "
        Private Sub LoadSampleInvoiceData()
            Dim strQry As String
            Dim strPOTypeDescr As String

            strPOTypeDescr = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")

            ' -- Load Invoice Header -----------------------------------------------
            strQry = " Select SMHdr.pRowID, SMHdr.SampleDate," & _
                    " ISNULL(SMHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                    " ISNULL(SMHdr.CompanyID,'') as CompanyID, ISNULL(Comp.DisplayName,'') as Company, " & _
                    " ISNULL(SMHdr.BuyerID, '') as BuyerID, ISNULL(Buyer.DisplayName,'') as Buyer," & _
                    " PaymentTerm = (CASE ISNULL(SMHdr.PaymentTerm, '') WHEN '' THEN ISNULL(gPayment.MainDescr,'') ELSE ISNULL(SMHdr.PaymentTerm, '') END )" & _
                    " From Sample_InvoiceHdr SMHdr " & _
                    " Left Join AssoHeader Cust On Cust.pRowID = SMHdr.CustomerID " & _
                    " Left Join AssoHeader Buyer On Buyer.pRowID = SMHdr.BuyerID " & _
                    " Left Join AssoHeader Comp On Comp.pRowID = SMHdr.CompanyID " & _
                    " Left Join GenMst gPayment On gPayment.pGenRowID = SMHdr.PaymentID  " & _
                    " Where SMHdr.pRowID = '" & Trim(strpRowID) & "'"

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

        End Sub
        Public Sub DisplaySampleInvoiceData()
            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Inspection No., Inspection Date -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Inspection No.&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & Trim(dtHdr.Rows(0).Item("pRowID")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight  BorderTop BorderBottom Questions'>&nbsp;Inspection Date&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("SampleDate"), intDtFormat) & "</td>")
            Response.Write("</tr>")

            ' ---- Vendor, Customer -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Buyer&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Replace(dtHdr.Rows(0).Item("Buyer"), "'", "&#39;") & "</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'&nbsp;>" & Replace(dtHdr.Rows(0).Item("Customer"), "'", "&#39;") & "</td>")
            Response.Write("</tr>")
            ' ---- Inspector, Activity -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Company&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;" & Replace(dtHdr.Rows(0).Item("Company"), "'", "&#39;") & "</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Patment Terms&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'&nbsp;>")
            Response.Write("<textarea name='txtPaymentTerms' id='txtDeliveryAddress' onblur='javascript:CheckTextAreaLength(this,2000)' class='InputNoBorder'  style = 'width:100%' rows='3' cols='80'>")
            Response.Write("" & Replace(Trim(dtHdr.Rows(0).Item("PaymentTerm")), "'", "&#39;") & " ")
            Response.Write("</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("</table>")


        End Sub

        Public Sub DisplayArticleIssueReportData()
            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Inspection No., Inspection Date -------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom BorderTop Questions Bold'>&nbsp;Article No.&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderTop BorderBottom Questions'>&nbsp;" & dtHdr.Rows(0).Item("IIVArticleNo") & "</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight  BorderTop BorderBottom Questions'>&nbsp;Issue Date&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight  BorderTop BorderBottom Questions'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ArticleDate"), intDtFormat) & "</td>")
            Response.Write("</tr>")

            ' ---- Vendor, Customer -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Buyer&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'&nbsp;>" & dtHdr.Rows(0).Item("AssoHdrDs") & "</td>")
            Response.Write("</tr>")
            ' ---- Inspector, Activity -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td  style='width:10%' class='Bold BorderLeft BorderRight BorderBottom Questions'>&nbsp;Company&nbsp;</td>")
            Response.Write("<td  style='width:40%' class='BorderRight BorderBottom Questions'>&nbsp;</td>")
            Response.Write("<td  style='width:10%' class='Bold BorderRight BorderBottom Questions'>&nbsp; &nbsp;</td>")
            Response.Write("<td  style='width:40%' class=' BorderRight BorderBottom Questions'&nbsp;>")

            Response.Write("</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("</table>")


        End Sub
#Region "Get Data"
        Private Function GetSampleInvoiceData() As Boolean
            Dim blnHdrDirty As Boolean
            blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaymentTerm", Trim(Request("txtPaymentTerms")), blnHdrDirty)
            Return blnHdrDirty
        End Function
#End Region
#Region "Save Data"
        Private Function SaveSampleInvoiceData() As Boolean
            Dim strSQL As String
            strSQL = " Update Sample_InvoiceHdr Set PaymentTerm ='" & Trim(dtHdr.Rows(0).Item("PaymentTerm")) & "'"
            strSQL &= " Where pRowID='" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
            Return True
        End Function
#End Region



#End Region

#Region " Product Offer Related "
#Region " Load Data "
        Private Sub LoadProductOfferData()
            Dim strQry As String

            ' -- Load Product Offer Header -----------------------------------------
            strQry = " Select " & _
                " ISNULL(OffHdr.OfferNo,'') As OfferNo, ISNULL(OffHdr.OfferName,'') As OfferName, " & _
                " OffHdr.OfferDt, OffHdr.OfferValidDt, " & _
                " OffHdr.ReportUnit, OffHdr.CountInPage, OffHdr.LeadTime As LeadTime, " & _
                " VendorName = (Case ISNULL(gdVendor.Name,'') When '' Then ISNULL(gdVendor.DisplayName,'') Else ISNULL(gdVendor.Name,'') End), " & _
                " CompanyName = (Case ISNULL(gdCompany.Name,'') When '' Then ISNULL(gdCompany.DisplayName,'') Else ISNULL(gdCompany.Name,'') End), " & _
                " CustomerName = (Case ISNULL(gdCustomer.Name,'') When '' Then ISNULL(gdCustomer.DisplayName,'') Else ISNULL(gdCustomer.Name,'') End) " & _
                " " & _
                " From Product_OfferHdr OffHdr " & _
                " Left Join AssoHeader gdVendor on gdVendor.pRowID = OffHdr.VendorID  " & _
                " Left Join AssoAddress VenAdd on VenAdd.AssoID = OffHdr.VendorID And VenAdd.AddrType = '01' " & _
                " Left Join AssoHeader gdCompany on gdCompany.pRowID = OffHdr.CompanyID  " & _
                " Left Join AssoHeader gdCustomer on gdCustomer.pRowID = OffHdr.CustomerID  " & _
                " Where OffHdr.pRowID = '" & Trim(strpRowID) & "'"

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
        End Sub
#End Region

#Region "ArticleIssue"
        Private Sub LoadArticleIssue()
            Dim strQry As String
            strQry = "Select AIH.pRowID,AIH.LocID,Isnull(AIH.IIVArticleNo,'') As IIVArticleNo,Isnull(AIH.ArticleSrNo,0) As ArticleSrNo,Isnull(AIH.CompanyID,'') As CompanyID,AIH.AssoType,AIH.AssoHdrID,Isnull(AIH.AssoContactID,'') As AssoContactID,AIH.ArticleDate," & _
                      "AIH.Purpose,AIH.IsReturnable,AIH.Status,Isnull(AIH.CancelID,'') As CancelID,Isnull(AIH.CancelReason,'') As CancelReason,Isnull(AIH.Remarks,'') As Remarks," & _
                      "AIH.recDirty,AIH.recEnable,AIH.recUser,AIH.recdt,AIH.recAddUser,AIH.recAdddt,Isnull(Asso.DisplayName,'') As AssoHdrDS," & _
                      "ISNULL(Addum.UserName,'') As recAddUserName, ISNULL(um.UserName,'') As recUserName " & _
                      "from ArticleIssueHdr AIH " & _
                      "Left Join UserMaster um On um.pUserID = AIH.recUser " & _
                      "Left Join UserMaster Addum On Addum.pUserID = AIH.recAddUser " & _
                      "Left JOIN AssoHeader Asso On Asso.pRowID = AIH.AssoHdrID " & _
                      "Where AIH.pRowID='" & strpRowID & "' "
            strQry &= "          " & Chr(253) & "            "

            strQry &= "Select AID.pRowID,AID.ArticleIssueHdrID,AID.SampleRqstHdrID,Isnull(AID.SizeID,'') As SizeID,Isnull(AID.ColorID,'') As ColorID,AID.ItemID,Isnull(AID.Qty,0) As Qty,AID.recEnable,AID.recDirty,"
            strQry &= "Left(ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))) as Item_Code, "
            strQry &= "Itm.IntroCode As Item_Ref_No, LTRIM(RTRIM(Itm.ItemDescr)) As Item_Description, "
            strQry &= "isnull(GenMst.NumVal1,0) As NumVal1, isnull(GenMst.NumVal2,0) As NumVal2,isnull(GenMst.NumVal3,0) As NumVal3, "
            strQry &= "Isnull(SRH.pRowiD,'') As SampleRqstHdrDS,Isnull(Color.MainDescr,'') As ColorDS "
            strQry &= "from ArticleIssueDtl AID "
            strQry &= "Inner Join ItemMst Itm on Itm.pRowID=AID.ItemID "
            strQry &= "Left Join GenMst on GenMst.pGenRowID = Itm.ProdID And GenID = '035'  "
            strQry &= "Left Join SampleRqstHdr SRH on SRH.pRowID=AID.SampleRqstHdrID "
            strQry &= "Left Join GenMst Color On Color.pGenRowID=AID.ColorID And Color.GenID='010' "
            strQry &= "Where AID.ArticleIssueHdrID='" & strpRowID & "' "

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
        End Sub
#End Region

#Region "Enquiry" 'Added by Niraj - 29-Apr-2016
        Private Sub LoadEnquiry()
            Dim strQry As String
            strQry = " Select MRTeam, TeamID, CustomerID, DeptID, EnquryType, ISNULL(Status,'00') As Status, ISNULL(en.EnqSource,'') As EnqSource, EnquiryDt, " & _
              " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Team.TeamDescr,'') as Team, ISNULL(umMR.UserName,'') as MR" & _
              " From Enqury en " & _
              " Left Join AssoHeader Cust On Cust.pRowID = en.CustomerID " & _
              " Left Join TeamHdr Team On Team.pRowID = en.TeamID " & _
              " Left Join SubTeamHeader umMR on umMR.pRowID = en.MRTeam " & _
              " Left Join GenMst gdEnqSource On gdEnqSource.pGenRowID = en.EnqSource And gdEnqSource.GenID = '593'" & _
              " Where en.pRowID = '" & Trim(strpRowID) & "'"

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
        End Sub
#End Region

#Region " Display Data "
        Public Sub DisplayProductOfferData()
            Response.Write("<table width='100%' cellpadding='0' cellspacing='0' >")
            ' ---- Offer No., Offer Date -----------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom questext Bold'>&nbsp;Offer No.&nbsp;</td>")
            Response.Write("<td colspan='3' style='width:40%' class='BorderRight BorderBottom questext'>&nbsp;" & Trim(dtHdr.Rows(0).Item("OfferNo")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight BorderBottom questext'>&nbsp;Offer Date&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderBottom questext'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("OfferDt"), intDtFormat) & "</td>")
            Response.Write("</tr>")
            '-----------------------------------------------------------------------

            ' ---- Offer Name, Offer Validity Date ---------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%' class='BorderLeft BorderRight BorderBottom questext Bold'>&nbsp;Offer Name&nbsp;</td>")
            Response.Write("<td colspan='3' style='width:40%' class='BorderRight BorderBottom questext'>&nbsp;" & Trim(dtHdr.Rows(0).Item("OfferName")) & "</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight BorderBottom questext'>&nbsp;Offer Valid Till&nbsp;</td>")
            Response.Write("<td style='width:40%' class='BorderRight BorderBottom questext'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("OfferValidDt"), intDtFormat) & "</td>")
            Response.Write("</tr>")
            '-----------------------------------------------------------------------

            '---------------Checkbox------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom questext Bold'>&nbsp;Dimension&nbsp;</td>")
            Response.Write("<td style='width:15%'class='BorderRight BorderBottom questext' valign='top'>")
            Response.Write(FrontObject.BuildHTMLRadioList("Inches~0|CM~1", "ReportUnit", Val(dtHdr.Rows(0).Item("ReportUnit")), , "", , True))
            Response.Write("</td>")

            Response.Write("<td nowrap style='width:10%'class='BorderRight BorderBottom questext Bold'>&nbsp;Count Per Page&nbsp;</td>")
            Response.Write("<td style='width:15%'class='BorderRight BorderBottom questext' valign='top'>")
            Response.Write(FrontObject.BuildHTMLRadioList("1~1|2~2|3~3|4~4|6~6", "CountInPage", Val(dtHdr.Rows(0).Item("CountInPage")), , "", , True))
            Response.Write("</td>")
            Response.Write("<td nowrap style='width:10%' class='Bold BorderRight BorderBottom questext'>&nbsp;Lead Time&nbsp;</td>")
            Response.Write("<td nowrap style='width:10%' class='BorderRight BorderBottom questext'>")
            Response.Write("<input type='text' id='txtLeadTime' name='txtLeadTime' maxLength='5' value='" & Val(dtHdr.Rows(0).Item("LeadTime")) & "' class='InputNoBorder questext' style='width:50px' >")
            Response.Write("&nbsp;Days</td>")
            Response.Write("</tr>")


            Response.Write("</table>")



        End Sub
#End Region

#Region " Get Data "
        Private Function GetProductOfferData() As Boolean
            Dim blnHdrDirty As Boolean

            blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ReportUnit", Val(Request("hdReportUnit")), blnHdrDirty)
            blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CountInPage", Val(Request("hdCountInPage")), blnHdrDirty)
            blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LeadTime", Val(Request("txtLeadTime")), blnHdrDirty)

            Return blnHdrDirty
        End Function
#End Region

#Region " Save Data "
        Private Function SaveProductOfferData() As Boolean
            Dim strSQL As String

            strSQL = " Update Product_OfferHdr Set ReportUnit = " & Val(dtHdr.Rows(0).Item("ReportUnit")) & ", " & _
                    "CountInPage = " & Val(dtHdr.Rows(0).Item("CountInPage")) & ", " & _
                    "LeadTime = " & Val(dtHdr.Rows(0).Item("LeadTime")) & " "

            strSQL &= " Where pRowID='" & Trim(strpRowID) & "' "

            If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
            Return True
        End Function
#End Region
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
            sbScript.Append(" InitJS('ReportGBSLEntry', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append("function changeFormType() {" & vbNewLine)
            sbScript.Append("   var iFormType = getInteger(GetValueByID('cboFormType','vcbo'));" & vbNewLine)
            sbScript.Append("   if(iFormType < 1) {" & vbNewLine)
            sbScript.Append("       SetValueByID('spnFormType', 'html', 'Means of Transport');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtMeansOfTransport', 'text', 'display', '');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtGSPItemType', 'text', 'display', 'none');" & vbNewLine)

            sbScript.Append("   var isPrePrinted = getInteger(GetValueByID('hdPrePrinted'));" & vbNewLine)
            sbScript.Append("   if(isPrePrinted < 1) {" & vbNewLine)
            sbScript.Append("       SetAttributeByID('tdRefNo', '', 'display', '');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('tdBookNoText', '', 'display', '');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('tdBookNoCaption', '', 'display', '');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            'sbScript.Append("   else {" & vbNewLine)
            'sbScript.Append("       SetAttributeByID('tdRefNo', '', 'display', 'none');" & vbNewLine)
            'sbScript.Append("       SetAttributeByID('tdBookNoText', '', 'display', 'none');" & vbNewLine)
            'sbScript.Append("       SetAttributeByID('tdBookNoCaption', '', 'display', 'none');" & vbNewLine)
            'sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       SetValueByID('spnFormType', 'html', 'GSP Item Type');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtMeansOfTransport', 'text', 'display', 'none');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtGSPItemType', 'text', 'display', '');" & vbNewLine)

            sbScript.Append("       SetAttributeByID('tdRefNo', '', 'display', 'none');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('tdBookNoText', '', 'display', 'none');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('tdBookNoCaption', '', 'display', 'none');" & vbNewLine)

            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function changePrintType() {" & vbNewLine)
            sbScript.Append("   var iFormType = getInteger(GetValueByID('cboFormType','vcbo'));" & vbNewLine)
            sbScript.Append("   SetValueByID('hdPrePrinted','',(getInteger(GetValueByID('hdPrePrinted')) == 0 ? 1 : 0));" & vbNewLine)
            sbScript.Append("   var isPrePrinted = getInteger(GetValueByID('hdPrePrinted'));" & vbNewLine)
            sbScript.Append("   if(isPrePrinted < 1) {" & vbNewLine)
            sbScript.Append("   if(iFormType < 1) {" & vbNewLine)
            sbScript.Append("       SetAttributeByID('tdRefNo', '', 'display', '');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('tdBookNoText', '', 'display', '');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('tdBookNoCaption', '', 'display', '');" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       SetAttributeByID('tdRefNo', '', 'display', 'none');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('tdBookNoText', '', 'display', 'none');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('tdBookNoCaption', '', 'display', 'none');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("       SetValueByID('rdPrePrinted_' + isPrePrinted, 'chk', true);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
