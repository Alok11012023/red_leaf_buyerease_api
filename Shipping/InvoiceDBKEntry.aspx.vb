Namespace BuyerEaseBH

    Partial Class InvoiceDBKEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As DataSet
        Public dtHdr, dtInvPOItem As DataTable
        Public strOptionID, strInvHdrID, strAuditLog, strRemoveStatus As String
        Public intMode, intDtFormat, intPOTypeID, intSaveSuccess, intSailedout As Integer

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

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strInvHdrID = Trim(Request("InvHdrID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
            Me.Title = "Invoice " & IIf(intPOTypeID = 26 Or intPOTypeID = 76, "Tax", "DBK") & " Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            ' ================= Load Header ==================================================================== 
            strQry = " Select Inv.pRowID As InvID, Inv.POType, Inv.InvNo, Inv.InvDt, Inv.Status, Inv.TaxType, Inv.WithForm, " & _
                " Inv.GoodRecDt, Inv.DcoumentRecDt, Inv.ETD, Inv.ExFactoryDt, " & _
                " ISNULL(Inv.LRID, '') as LRID, ISNULL(umLR.UserName,'') as LRName, " & _
                " Inv.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " Inv.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(Inv.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(Inv.CurrencyID, '') As CurrencyID, Inv.ConRateINR, " & _
                " Currency = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                " ISNULL(Inv.AWBNO, '') As AWBNO, ISNULL(awb.AWBNo,'') As AwbBlNo, awb.AWBDate As AwbBlDate, ISNULL(awb.HAWBNo,'') As hAwbNo, " & _
                " ISNULL(Vessel.pRowID,'') As VesselID, ISNULL(Vessel.VesselDescr,'') As VesselDescr, " & _
                " Vessel.ETD As VesselETD, Vessel.ActETD As VesselActETD, "
            If CommonFxn.User.ContactType = 1 Then      ' Customer
                strQry &= " (Case ISNULL(Inv.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then  ' Vendor
                strQry &= " (Case ISNULL(Inv.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '00' Else '-1' End) As TeamMode, "
            Else
                strQry &= " ISNULL((" & POFxn.GetLRTeamMode("Inv", CommonFxn.User.ID) & "),'-1') As TeamMode, "
            End If

            strQry &= " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Inv.recAddDt) As recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Inv.recDt) As recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName " & _
                " From InvoiceHdr Inv " & _
                " Left Join AssoHeader Cust On Cust.pRowID = Inv.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = Inv.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = Inv.CompanyID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = Inv.LRID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = Inv.CurrencyID " & _
                " Left Join UserMaster um On um.pUserID = Inv.recUser " & _
                " Left Join UserMaster Addum On Addum.pUserID = Inv.recAddUser " & _
                " Left Join VesselAWBDtl awb On awb.pRowID = Inv.AWBNo " & _
                " Left Join VesselHeader vessel On vessel.pRowID = awb.VesselHdrID " & _
                " Where Inv.pRowID = '" & strInvHdrID & "'"

            If CommonFxn.User.ContactType > 0 Then
                strQry &= " And " & IIf(CommonFxn.User.ContactType = 2, "Inv.VendorID", "Inv.CustomerID") _
                    & " = '" & CommonFxn.User.ContactID & "' "
                If CommonFxn.User.ContactType = 2 Then strQry &= " And Convert(int, Inv.POType) <> 41 "
                'If Trim(CommonFxn.User.AssoContactID) <> "" Then
                '    strQry &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePODtl InvDtl " & _
                '        "               Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                '        "               Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                '        "               Where InvDtl.InvHdrID = INV.pRowID " & _
                '        "                   And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & _
                '        "                               = '" & Trim(CommonFxn.User.AssoContactID) & "' ) "
                'End If
            End If
            '-------------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            dtHdr = Dataset.Tables(0)
            If dtHdr.Rows.Count < 1 Then Return False
            If Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False
            intPOTypeID = Val(dtHdr.Rows(0).Item("POType"))
            '-------------------------------------------------------------------------

            ''-- Audit Trail ---------------------------------------------------------
            strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recAddUserName"))
            If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            '-------------------------------------------------------------------------

            '--- Set Mode ------------------------------------------------------------
            If InStr("--20--50--", Trim(dtHdr.Rows(0).Item("Status"))) > 0 _
                    Or Val(dtHdr.Rows(0).Item("TeamMode")) > 0 _
                    Or Trim(dtHdr.Rows(0).Item("AWBNo")) <> "" Then
                intMode = 0
            Else
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            End If
            btnUpdate.Visible = intMode > 0
            '-------------------------------------------------------------------------
            ' ================================================================================================== 

            '' -- Load Invoice PO Item Details ----------------------------------------
            strQry = " Select POHdr.pRowID As POID, POItemHdr.pRowID As POItemHdrID, POItemDtl.pRowID As POItemDtlID, InvItem.pRowID As InvItemID, " & _
                " " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " ISNULL(POHdr.IIPoNo,'') AS IIPoNo, POHdr.Status as POStatus, POHdr.OrderType, " & _
                " ISNULL(gdPOLevel.MainDescr,'') As POLevelDescr," & _
                " POItemHdr.Status as ItemStatus, POItemStatus = (Case When POItemHdr.Status > 0 Then POItemHdr.Status Else Convert(int,POHdr.status) End), " & _
                " ISNULL(POItemHdr.ItemID,'') As SetItemID, ISNULL(setItem.ItemNo,'') As SetItemNo, ISNULL(setItem.ItemDescr,'') As SetItemDescr, ISNULL(POItemHdr.ItemSet,'') As ItemSet, " & _
                " ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef,  ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef,  ISNULL(POItemHdr.UPCNo,'') As UPCNo, " & _
                " ISNULL(POItemHdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(POItemHdr.ColorID,'') as SetColorID, ISNULL(GenColor.MainDescr,'') as SetColor, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, POItemHdr.InDCDate, POItemHdr.InStoreDate, " & _
                " " & _
                " ISNULL(POItemDtl.ItemID,'') As ItemID, ISNULL(itm.ItemNo,'') As ItemNo, ISNULL(itm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(POItemDtl.ColorID,'') as ColorID, ISNULL(itmColor.MainDescr,'') as Color, " & _
                " ISNULL(itm.ProdID,'') As ProdID, ISNULL(gdProd.MainDescr,'') As ProdDescr, " & _
                " ISNULL(itm.ComposID,'') As ComposID, ISNULL(gdCompos.MainDescr,'') As ComposDescr, " & _
                " ISNULL(itm.QCatgID,'') As QCatgID, ISNULL(gdQCatg.MainDescr,'') As QCatgDescr, " & _
                " ISNULL(POHdr.PriceTermID,'') As PriceTermID, " & _
                " PriceTermDescr = (Case ISNULL(gdPriceTerm.Abbrv,'') When '' Then ISNULL(gdPriceTerm.MainDescr,'') Else ISNULL(gdPriceTerm.Abbrv,'') End), " & _
                " NetWt = itm.Weight * (Case itm.WeightUnit When 1 Then 0.453 Else 1 End), " & _
                " " & _
                " ISNULL(POItemDtl.DBKCommodityID,'') As DBKCommodityID, ISNULL(gdDBK.chrVal1,'') As DBKCommodityDescr, ISNULL(gdDBK.MainDescr,'') As DBKSrNo, " & _
                " ISNULL(gdDBK.numVal1,0) As DBKPage, ISNULL(gdDBK.numVal2,0) As DBKRate, 0 as DBKDetailDirty, " & _
                " TaxPage = ISNULL(Case (iHdr.TaxType*10) + iHdr.WithForm " & _
                "                       When 11 Then POItemDtl.CSTwForm When 10 Then POItemDtl.CSTwoForm " & _
                "                       When 1 Then POItemDtl.VATwForm Else POItemDtl.VATwoForm End,-1), " & _
                " " & _
                " ISNULL(POItemHdr.Qty * POItemDtl.QtySet,0) As OrderQty, ISNULL(POItemDtl.ItemPrice,0) As ItemPrice, " & _
                " ISNULL(InvItem.ShippedQty * POItemDtl.QtySet,0) As InvoiceQty " & _
                " " & _
                " From InvoicePODtl InvItem " & _
                " Inner Join InvoiceHdr iHdr On iHdr.pRowID = InvItem.InvHdrID " & _
                " Inner Join POItemHdr On POItemHdr.pRowID = InvItem.POItemHdrID " & _
                " Inner Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " Left Join ItemMst setItem On setItem.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst GenColor On GenColor.pGenRowID = POItemHdr.ColorID and GenColor.GenID = '010' " & _
                " Inner Join ItemMst itm On itm.pRowID = POItemDtl.ItemID " & _
                " Left join GenMst itmColor On itmColor.pGenRowID = POItemDtl.ColorID and itmColor.GenID = '010' " & _
                " Left join GenMst gdProd On gdProd.pGenRowID = itm.ProdID " & _
                " Left join GenMst gdCompos On gdCompos.pGenRowID = itm.ComposID " & _
                " Left join GenMst gdQCatg On gdQCatg.pGenRowID = itm.QCatgID " & _
                " Left join GenMst gdDBK On gdDBK.pGenRowID = POItemDtl.DBKCommodityID " & _
                " Left Join GenMst gdPriceTerm On gdPriceTerm.pGenRowID = POHdr.PriceTermID " & _
                " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = POHdr.POLevelID " & _
                " Where InvItem.InvHdrID = '" & dtHdr.Rows(0).Item("InvID") & "' " & _
                " Order by POID, POItemHdrID, InvItemID "
            Dataset = CommonFxn.GetData(strQry)
            dtInvPOItem = Dataset.Tables(0)
            ''-------------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Fill Invoice PO Item Detail "
        Public Sub FillInvoicePOItemGrid()
            If IsNothing(dtInvPOItem) Then Exit Sub
            If dtInvPOItem.Rows.Count < 1 Then Exit Sub

            ' == Put Table Title ======================================================================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            Response.Write("<tr height='20'>")
            Response.Write("<td nowrap  align='left' colspan='" & IIf(intPOTypeID = 26 Or intPOTypeID = 76, 14, 18) & "' class='BorderLeftSilver BorderTopSilver BorderRightSilver silver questions Bold SmallCaps'>")
            Response.Write("&nbsp;Item Details&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            ' == Put Column Heading ===================================================================================
            Response.Write("<tr>")
            Response.Write("<td width='2%' rowspan='2' nowrap valign=middle align=center class='silver BorderLeftSilver BorderTopSilver BorderRightWhite Bold XXSmall'>Sr.<br />No.</td>")
            Response.Write("<td width='10%' rowspan='2' nowrap valign=middle align=center class='silver BorderTopSilver BorderRightWhite Bold XXSmall'>PO No.</td>")
            Response.Write("<td width='44%' colspan='6' nowrap valign=middle align=center class='silver BorderTopSilver BorderRightWhite Bold XXSmall'>Item Reference</td>")
            If intPOTypeID = 26 Or intPOTypeID = 76 Then
                Response.Write("<td width='16%' colspan='3' nowrap valign=middle align=center class='silver BorderTopSilver BorderRightWhite Bold XXSmall'>Invoice</td>")
                Response.Write("<td width='28%' colspan='3' nowrap valign=middle align=center class='silver BorderTopSilver BorderRightSilver Bold XXSmall'>" & IIf(dtHdr.Rows(0).Item("TaxType") = 1, "CST", "VAT") & " " & IIf(dtHdr.Rows(0).Item("WithForm") = 1, "with", "without") & " Form</td>")
            Else
                Response.Write("<td width='16%' colspan='4' nowrap valign=middle align=center class='silver BorderTopSilver BorderRightWhite Bold XXSmall'>Invoice</td>")
                Response.Write("<td width='8%' colspan='6' nowrap valign=middle align=center class='silver BorderTopSilver BorderRightSilver Bold XXSmall'>")
                Response.Write(IIf(intMode > 0, "<a class='AncHomePage XXSmall' href='javascript:CallForm(" & Chr(34) & "455" & Chr(34) & ")'>Duty Drawback†</a>", "Duty Drawback") & "</td>")
            End If
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td width='10%' colspan='2' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Item Code</td>")
            Response.Write("<td width='10%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Product</td>")
            Response.Write("<td width='10%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Composition</td>")
            Response.Write("<td width='10%' valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51") & "</td>")
            Response.Write("<td width='4%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Weight<br />in Kgs<br />per piece</td>")

            Response.Write("<td width='4%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Invoice<br />Qty</td>")
            Response.Write("<td width='6%' colspan='2' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Invoice<br />Value in " & Trim(dtHdr.Rows(0).Item("Currency")) & "</td>")
            If intPOTypeID <> 26 And intPOTypeID <> 76 Then Response.Write("<td width='4%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>FOB Value<br />in " & CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name) & "</td>")

            If intPOTypeID = 26 Or intPOTypeID = 76 Then
                Response.Write("<td style='width: 1%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>No<br />Tax</td>")
                Response.Write("<td style='width: 2%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>%age</td>")
                Response.Write("<td style='width: 6%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightSilver Bold XXSmall'>Amount</td>")
            Else
                Response.Write("<td style='width: 6%' colspan='2' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Sr. No.</td>")
                Response.Write("<td style='width: 2%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>%age</td>")
                Response.Write("<td style='width: 2%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Rate <br/>per Kg</td>")
                Response.Write("<td style='width: 2%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Amount</td>")
                Response.Write("<td style='width: 16%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightSilver Bold XXSmall'>Commodity</td>")
            End If

            Response.Write("</tr>")
            ' =========================================================================================================
            Dim j As Integer
            Dim strValue, strPORef, strItemRef, strItemBody, strTooltip, strLastPOID, strLastPOItemHdrID As String
            Dim blnPORepeat, blnPOItemRepeat As Boolean
            Dim dblItemForex, dblItemFOBLocal, dblValueComponentRatio, dblDBKAmount1, dblDBKAmount2 As Double
            Dim dblGInvoiceForex, dblGInvoiceFOBLocal, dblGDBKAmount As Double

            strLastPOID = "" : strLastPOItemHdrID = ""
            dblGInvoiceForex = 0 : dblGInvoiceFOBLocal = 0 : dblGDBKAmount = 0
            dblValueComponentRatio = POFxn.GetInvoiceComponentValues(strInvHdrID, False)

            For j = 0 To dtInvPOItem.Rows.Count - 1

                blnPORepeat = dtInvPOItem.Rows(j).Item("POID") = strLastPOID
                blnPOItemRepeat = dtInvPOItem.Rows(j).Item("POItemHdrID") = strLastPOItemHdrID

                ' ------ Build PO Ref --------------------------------------------------------
                strPORef = IIf(Trim(dtInvPOItem.Rows(j).Item("BuyerPONo")) = "", Trim(dtInvPOItem.Rows(j).Item("IIPONo")), Trim(dtInvPOItem.Rows(j).Item("BuyerPONo")))
                ' ----------------------------------------------------------------------------

                ' ------ Build Item Ref ------------------------------------------------------
                strItemRef = ""
                If Trim(dtInvPOItem.Rows(j).Item("CustomerItemRef")) <> "" Then
                    strItemRef &= Trim(dtInvPOItem.Rows(j).Item("CustomerItemRef"))
                ElseIf Trim(dtInvPOItem.Rows(j).Item("SetItemID")) = "" Then
                    strItemRef &= Trim(dtInvPOItem.Rows(j).Item("ItemSet"))
                Else
                    strItemRef &= FrontObject.removeZeros(dtInvPOItem.Rows(j).Item("SetItemNo"), 2)
                End If
                If Trim(dtInvPOItem.Rows(j).Item("SetColor")) <> "" Then strItemRef &= " (" & Trim(dtInvPOItem.Rows(j).Item("SetColor")) & ")"
                ' ----------------------------------------------------------------------------

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(dtInvPOItem.Rows(j).Item("BuyerPONo")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(intPOTypeID > 50, "76~31~16", "76~21~16"))) & " No.:</b> " & Replace(Trim(dtInvPOItem.Rows(j).Item("BuyerPONo")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(intPOTypeID > 50, "72~31~31", "72~21~21"))) & ":</b> " & Trim(dtInvPOItem.Rows(j).Item("IIPONO")) & "<br />"
                strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtInvPOItem.Rows(j).Item("POID")), 3) & "<br />"
                If Trim(dtInvPOItem.Rows(j).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtInvPOItem.Rows(j).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                If Trim(dtInvPOItem.Rows(j).Item("SetItemNo")) <> "" Then strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtInvPOItem.Rows(j).Item("SetItemNo")), 2)), "'", "&#039;")
                If Trim(dtInvPOItem.Rows(j).Item("SetColor")) <> "" Then strItemBody &= " (" & Replace(Trim(dtInvPOItem.Rows(j).Item("SetColor")), "'", "&#039;") & ")"
                strItemBody &= "<br />"
                If Trim(dtInvPOItem.Rows(j).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Customer Item Description:</b> " & Replace(Replace(Replace(Trim(dtInvPOItem.Rows(j).Item("CustomerItemDescr")), "'", "&#039;"), Chr(13), "<br />"), Chr(10), "") & "<br />"
                strItemBody &= "<br />"

                If dtInvPOItem.Rows(j).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtInvPOItem.Rows(j).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                If Trim(dtInvPOItem.Rows(j).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Trim(dtInvPOItem.Rows(j).Item("POLevelDescr")) & "<br />"
                If dtInvPOItem.Rows(j).Item("POStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>PO is " & IIf(dtInvPOItem.Rows(j).Item("POStatus") = "65", "Closed", IIf(dtInvPOItem.Rows(j).Item("POStatus") = "50", "Cancelled", IIf(dtInvPOItem.Rows(j).Item("POStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
                End If
                If dtInvPOItem.Rows(j).Item("ItemStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>Item is " & IIf(dtInvPOItem.Rows(j).Item("ItemStatus") = "65", "Closed", IIf(dtInvPOItem.Rows(j).Item("ItemStatus") = "50", "Cancelled", IIf(dtInvPOItem.Rows(j).Item("ItemStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
                End If
                strItemBody &= "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtInvPOItem.Rows(j).Item("POItemStatus") = 65, "Closed", IIf(dtInvPOItem.Rows(j).Item("POItemStatus") = 50, "Cancel", IIf(dtInvPOItem.Rows(j).Item("POItemStatus") = 20, "On Hold", ""))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td align='right' valign='top' nowrap class='BorderLeftSilver BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions'>")
                Response.Write("&nbsp;" & (j + 1) & ".&nbsp;")
                Response.Write("<input type='hidden' id='hdPOItemDtlID' id='hdPOItemDtlID' value='" & Trim(dtInvPOItem.Rows(j).Item("POItemDtlID")) & "' />")
                Response.Write("</td>")

                ' PO No.
                If Not blnPORepeat Then
                    Response.Write("<td " & strTooltip & " rowspan='" & dtInvPOItem.Select("POID = '" & dtInvPOItem.Rows(j).Item("POID") & "'").Length & "' " _
                        & " width='10%' align='left' valign='top' class='BorderRight BorderTopSilver questions'>")
                    strValue = IIf(InStr("__20__50__", "_" & Format(Val(dtInvPOItem.Rows(j).Item("POStatus")), "00") & "_") > 0, "ErrorMessage", "questions")
                    Response.Write("<a href=javascript:CallForm('BPO','" & dtInvPOItem.Rows(j).Item("POID") & "') class='" & strValue & "'>")
                    Response.Write(strPORef & "</a>")
                    Response.Write("&nbsp;</td>")
                End If

                ' Set Code
                If Not blnPOItemRepeat Then
                    Response.Write("<td width='6%' rowspan='" & dtInvPOItem.Select("POItemHdrID = '" & dtInvPOItem.Rows(j).Item("POItemHdrID") & "'").Length & "' " _
                        & " align='left' valign='top' class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & "questions'>")
                    If Not blnPOItemRepeat Then
                        strValue = IIf(InStr("__20__50__", "_" & Format(Val(dtInvPOItem.Rows(j).Item("ItemStatus")), "00") & "_") > 0, "ErrorMessage", "questions")
                        Response.Write("<a href=javascript:CallForm('POI','" & dtInvPOItem.Rows(j).Item("POID") & "','" & dtInvPOItem.Rows(j).Item("POItemHdrID") & "') class='" & strValue & "'>")
                        Response.Write(strItemRef & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")
                End If

                ' Item Code
                Response.Write("<td width='4%' align='left' valign='top' class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & "questions'>")
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strValue = Trim(dtInvPOItem.Rows(j).Item("ItemNo"))
                Else
                    strValue = FrontObject.removeZeros(dtInvPOItem.Rows(j).Item("ItemNo"), 2)
                End If
                If Trim(dtInvPOItem.Rows(j).Item("Color")) <> "" Then strValue &= " (" & Trim(dtInvPOItem.Rows(j).Item("Color")) & ")"
                Response.Write("<a href=javascript:CallForm('SET','" & dtInvPOItem.Rows(j).Item("ItemID") & "') class='questions'>")
                Response.Write(strValue & "</a>")
                Response.Write("&nbsp;</td>")

                ' Product
                Response.Write("<td width='10%' align='left' valign='top' class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & "questions'>")
                Response.Write(Trim(dtInvPOItem.Rows(j).Item("ProdDescr")) & "&nbsp;</td>")

                ' Composition
                Response.Write("<td width='10%' align='left' valign='top' class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & "questions'>")
                Response.Write(Trim(dtInvPOItem.Rows(j).Item("ComposDescr")) & "&nbsp;</td>")

                ' Quota Catg
                Response.Write("<td width='10%' align='left' valign='top' class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & "questions'>")
                Response.Write(Trim(dtInvPOItem.Rows(j).Item("QCatgDescr")) & "&nbsp;</td>")

                ' Weight per piece
                Response.Write("<td width='4%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions'>")
                Response.Write("<input id='txtNetWt' name='txtNetWt' type='text' value='" & Format(dtInvPOItem.Rows(j).Item("NetWt"), "#.####") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right' />")
                Response.Write("</td>")

                ' Invoice Qty
                Response.Write("<td width='4%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions'>")
                Response.Write("<input id='txtInvoiceQty' name='txtInvoiceQty' type='text' value='" & Format(dtInvPOItem.Rows(j).Item("InvoiceQty"), "#.####") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right' />")
                Response.Write("</td>")

                ' Price Terms
                If Not blnPORepeat Then
                    Response.Write("<td " & strTooltip & " rowspan='" & dtInvPOItem.Select("POID = '" & dtInvPOItem.Rows(j).Item("POID") & "'").Length & "' " _
                        & " width='2%' align='left' valign='top' class='BorderRight BorderTopSilver questions'>")
                    Response.Write(Trim(dtInvPOItem.Rows(j).Item("PriceTermDescr")) & "&nbsp;</td>")
                End If

                dblItemForex = dtInvPOItem.Rows(j).Item("ItemPrice") * dtInvPOItem.Rows(j).Item("InvoiceQty")
                dblDBKAmount1 = 0 : dblDBKAmount2 = 0
                If intPOTypeID = 26 Or intPOTypeID = 76 Then
                    If dtInvPOItem.Rows(j).Item("TaxPage") > 0 Then
                        dblDBKAmount1 = System.Math.Round(dblItemForex * dtInvPOItem.Rows(j).Item("TaxPage") / 100, 2)
                    End If
                    dblDBKAmount2 = dblDBKAmount1
                Else
                    dblItemFOBLocal = dblItemForex * IIf(dtHdr.Rows(0).Item("ConRateINR") > 0, dtHdr.Rows(0).Item("ConRateINR"), 1)
                    dblItemFOBLocal = dblItemFOBLocal * (1 + dblValueComponentRatio)
                    dblDBKAmount1 = System.Math.Round(dblItemFOBLocal * dtInvPOItem.Rows(j).Item("DBKPage") / 100, 2)
                    dblDBKAmount2 = System.Math.Round(dtInvPOItem.Rows(j).Item("NetWt") * dtInvPOItem.Rows(j).Item("InvoiceQty") * dtInvPOItem.Rows(j).Item("DBKRate") / 1000, 2)
                    If dblDBKAmount2 <= 0 Then dblDBKAmount2 = dblDBKAmount1
                End If
                dblGInvoiceForex += dblItemForex
                dblGInvoiceFOBLocal += dblItemFOBLocal
                dblGDBKAmount += System.Math.Min(dblDBKAmount1, dblDBKAmount2)

                ' Invoice Value
                Response.Write("<td width='4%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions'>")
                Response.Write("<input id='txtItemForex' name='txtItemForex' type='text' value='" & Format(dblItemForex, "#.####") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right' />")
                Response.Write("</td>")

                If intPOTypeID = 26 Or intPOTypeID = 76 Then
                    ' No Tax
                    Response.Write("<td width='2%' align='center' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions" & IIf(intMode > 0, " yellow", "") & "'>")
                    Response.Write("<input id='chkItemTaxPage' name='chkItemTaxPage' type='checkbox' value='1' " & IIf(intMode > 0, "onclick='SetTaxPage(" & j & ")'", "disabled") & " " & IIf(dtInvPOItem.Rows(j).Item("TaxPage") = 0, "checked", "") & " />")
                    Response.Write("</td>")

                    ' Tax %age
                    Response.Write("<td width='2%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions" & IIf(intMode > 0, " yellow", "") & "'>")
                    Response.Write("<input id='txtItemTaxPage' name='txtItemTaxPage' type='text' value='" & IIf(dtInvPOItem.Rows(j).Item("TaxPage") > 0, Format(dtInvPOItem.Rows(j).Item("TaxPage"), "##0.####"), "") & "' " & IIf(intMode > 0, "onchange='CalcTaxAmount(" & j & ")'", "readonly") & " class='" & IIf(intMode > 0, "InputBorder yellow", "InputNoBorder") & " questions' style='width:80px; text-align:Right;" & IIf(dtInvPOItem.Rows(j).Item("TaxPage") = 0, "visibility:hidden", "") & "" & IIf(dtInvPOItem.Rows(j).Item("TaxPage") < 0, "Border-color:red", "") & "' />")
                    Response.Write("</td>")

                    ' Tax Amount
                    Response.Write("<td width='6%' align='right' valign='top' nowrap class='BorderRightSilver " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions'>")
                    Response.Write("<input id='txtItemDBKAmount' name='txtItemDBKAmount' type='text' value='" & Format(dblDBKAmount1, "#.####") & "' readonly class='InputNoBorder questions XXSmall' style='width:100px; text-align:Right' />")
                    Response.Write("</td>")
                Else
                    ' FOB Value in INR
                    Response.Write("<td width='4%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions'>")
                    Response.Write("<input id='txtItemFOBLocal' name='txtItemFOBLocal' type='text' value='" & Format(dblItemFOBLocal, "#.####") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right' />")
                    Response.Write("</td>")

                    ' DBK Sr. No.
                    Response.Write("<td width='4%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions' id='tdItemDBKSrNo'>")
                    If Trim(dtInvPOItem.Rows(j).Item("DBKSrNo")) <> "" Then
                        Response.Write("" & Replace(dtInvPOItem.Rows(j).Item("DBKSrNo"), "'", "&#39;") & "")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                    Response.Write("<td width='2%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions'>")
                    Response.Write("<input type=text name='txtItemDBKSrNo1' id='txtItemDBKSrNo1' value='' style='width:0px; height:0px' onfocus='GetDBKValues(" & j & ")' />")
                    Response.Write("<input type=hidden name='hdItemDBKCommodityID' id='hdItemDBKCommodityID' value='" & dtInvPOItem.Rows(j).Item("DBKCommodityID") & "' />")
                    Response.Write("<input type=hidden name='hdItemDBKSrNo' id='hdItemDBKSrNo' value='" & Replace(dtInvPOItem.Rows(j).Item("DBKSrNo"), "'", "&#39;") & "' readonly class='InputNoBorder questions' style='Width:60px' />")
                    Response.Write("<input type=hidden name='hdItemDBKCommodityDescr' id='hdItemDBKCommodityDescr' value='" & Replace(Replace(Replace(dtInvPOItem.Rows(j).Item("DBKCommodityDescr"), "'", "&#39;"), Chr(10), ""), Chr(13), "<br />") & "' />")
                    If intMode > 0 Then
                        Response.Write("<IMG style='cursor: pointer' onclick='OpenDBKHelp(" & j & ")' alt='' src='../sysimages/help.gif' name='imgHelp' id='imgHelp' />")
                        If dtInvPOItem.Rows.Count > 1 Then
                            Response.Write("<IMG style='CURSOR: pointer;" & IIf(Trim(dtInvPOItem.Rows(j).Item("DBKCommodityID")) = "", "visibility:hidden", "") & "' onclick='CopyDBK(0, " & j & ")' alt='Copy  DBK Values' src='../sysImages/icon_copy.gif' name='imgDBKCopy' id='imgDBKCopy' />")
                            Response.Write("<IMG style='CURSOR: pointer;visibility:hidden' onclick='CopyDBK(1, " & j & ")' alt='Paste DBK Values' src='../sysImages/icon_paste.gif' name='imgDBKPaste' id='imgDBKPaste' />")
                        End If
                    End If
                    Response.Write("&nbsp;</td>")

                    ' DBK %age
                    Response.Write("<td width='2%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions'>")
                    Response.Write("<input id='txtItemDBKPage' name='txtItemDBKPage' type='text' value='" & Format(dtInvPOItem.Rows(j).Item("DBKPage"), "#.####") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right' />")
                    Response.Write("</td>")

                    ' DBK Rate
                    Response.Write("<td width='2%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions'>")
                    Response.Write("<input id='txtItemDBKRate' name='txtItemDBKRate' type='text' value='" & Format(dtInvPOItem.Rows(j).Item("DBKRate"), "#.####") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right' />")
                    Response.Write("</td>")

                    ' DBK Amount
                    Response.Write("<td width='2%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions'>")
                    Response.Write("<input id='txtItemDBKAmount' name='txtItemDBKAmount' type='text' value='" & Format(System.Math.Min(dblDBKAmount1, dblDBKAmount2), "#.####") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right' />")
                    Response.Write("</td>")

                    ' DBK Commodity
                    Response.Write("<td width='16%' align='left' valign='top' class='BorderRightSilver " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questions' id='tdItemDBKCommodityDescr'>")
                    Response.Write(Replace(Replace(Replace(dtInvPOItem.Rows(j).Item("DBKCommodityDescr"), "'", "&#39;"), Chr(10), ""), Chr(13), "<br />"))
                    Response.Write("&nbsp;</td>")
                End If
                Response.Write("</tr>")

                strLastPOID = dtInvPOItem.Rows(j).Item("POID")
                strLastPOItemHdrID = dtInvPOItem.Rows(j).Item("POItemHdrID")
            Next
            ' --------------------------------------------------------------------------

            ' ------ Grand Total -------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td align='right' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")
            Response.Write("<td width='10%' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")
            Response.Write("<td width='10%' colspan='2' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")
            Response.Write("<td width='10%' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")
            Response.Write("<td width='10%' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")
            Response.Write("<td width='10%' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")
            Response.Write("<td width='4%' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")
            Response.Write("<td width='4%' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")

            ' Invoice Value
            Response.Write("<td width='6%' colspan='2' align='right' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>")
            Response.Write("<input id='txtGForex' name='txtGForex' type='text' value='" & Format(dblGInvoiceForex, "#.####") & "' readonly class='silver InputNoBorder questions Bold' style='width:100%; text-align:Right' />")
            Response.Write("</td>")

            If intPOTypeID = 26 Or intPOTypeID = 76 Then
                Response.Write("<td width='2%' colspan='2' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")

                ' Tax Amount
                Response.Write("<td width='6%' align='right' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightSilver questions'>")
                Response.Write("<input id='txtGDBKAmount' name='txtGDBKAmount' type='text' value='" & Format(dblGDBKAmount, "#.####") & "' readonly class='silver InputNoBorder questions Bold' style='width:100%; text-align:Right' />")
                Response.Write("</td>")
            Else
                ' FOB Value in INR
                Response.Write("<td width='4%' align='right' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>")
                Response.Write("<input id='txtGFOBLocal' name='txtGFOBLocal' type='text' value='" & Format(dblGInvoiceFOBLocal, "#.####") & "' readonly class='silver InputNoBorder questions Bold' style='width:100%; text-align:Right' />")
                Response.Write("</td>")

                Response.Write("<td width='6%' colspan='2' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")
                Response.Write("<td width='2%' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")
                Response.Write("<td width='2%' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")

                ' DBK Amount
                Response.Write("<td width='2%' align='right' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>")
                Response.Write("<input id='txtGDBKAmount' name='txtGDBKAmount' type='text' value='" & Format(dblGDBKAmount, "#.####") & "' readonly class='silver InputNoBorder questions Bold' style='width:100%; text-align:Right' />")
                Response.Write("</td>")

                Response.Write("<td width='16%' align='left' valign='top' nowrap class='silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightSilver questions'>&nbsp;</td>")
            End If
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------

            Response.Write("</table>")

        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim blnPOItemDtlDirty As Boolean

            ' -- Get Form Values to Datatables ------------------------
            blnPOItemDtlDirty = GetInvoicePOItemDetails()
            '----------------------------------------------------------

            ' -- Begin Trans -------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            '-- Save DBK Details ----------------------------------------
            If blnPOItemDtlDirty Then
                If Not SaveInvoicePOItemDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            '-- End DBK Detail -----------------------------------------
            If intPOTypeID = 26 Or intPOTypeID = 76 Then
                POFxn.RecalculateInvoiceValuesDomestic(strInvHdrID)
            Else
                POFxn.RecalculateInvoiceValues(strInvHdrID)
            End If

            CommonFxn.ExecuteQuery("Commit Tran")

            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) & Trim(strRemoveStatus) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode) _
                & IIf(Trim(str0ErrCode) <> "" And Trim(strRemoveStatus) <> "", " PLUS ", "") _
                & IIf(Trim(strRemoveStatus) <> "", "Some of the record(s) could not be removed", "")
        End Sub

#Region " Get & Save DBK Details "
        Private Function SaveInvoicePOItemDetails() As Boolean
            Dim i As Integer
            Dim strQry, strValue As String
            For i = 0 To dtInvPOItem.Rows.Count - 1
                If Val(dtInvPOItem.Rows(i).Item("DBKDetailDirty")) > 0 Then
                    strQry = "Update POItemDtl set "
                    If intPOTypeID = 26 Or intPOTypeID = 76 Then
                        strQry &= " " & IIf(dtHdr.Rows(0).Item("TaxType") = 1, "CST", "VAT") & IIf(dtHdr.Rows(0).Item("WithForm") = 1, "w", "wo") & "Form = " _
                            & IIf(dtInvPOItem.Rows(i).Item("TaxPage") < 0, "null", dtInvPOItem.Rows(i).Item("TaxPage")) & " "
                    Else
                        strQry &= " DBKCommodityID = " & IIf(Trim(dtInvPOItem.Rows(i).Item("DBKCommodityID")) = "", "null", "'" & Trim(dtInvPOItem.Rows(i).Item("DBKCommodityID")) & "'") & " "
                    End If
                    strQry &= " Where pRowID = '" & dtInvPOItem.Rows(i).Item("POItemDtlID") & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ' ----- Build Reference -----------------------------------
                        strValue = IIf(Trim(dtInvPOItem.Rows(i).Item("BuyerPONo")) = "", Trim(dtInvPOItem.Rows(i).Item("IIPONo")), Trim(dtInvPOItem.Rows(i).Item("BuyerPONo"))) & " - "
                        If Trim(dtInvPOItem.Rows(0).Item("CustomerItemRef")) <> "" Then
                            strValue &= Trim(dtInvPOItem.Rows(0).Item("CustomerItemRef"))
                        ElseIf Trim(dtInvPOItem.Rows(0).Item("ItemID")) = "" Then
                            strValue &= Trim(dtInvPOItem.Rows(0).Item("ItemSet"))
                        Else
                            strValue &= FrontObject.removeZeros(dtInvPOItem.Rows(0).Item("SetItemNo"), 2)
                        End If
                        If Trim(dtInvPOItem.Rows(0).Item("SetColor")) <> "" Then strValue &= " (" & Trim(dtInvPOItem.Rows(0).Item("SetColor")) & ")"
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            strValue &= " / " & Trim(dtInvPOItem.Rows(0).Item("ItemNo"))
                        Else
                            strValue &= " / " & FrontObject.removeZeros(dtInvPOItem.Rows(0).Item("ItemNo"), 2)
                        End If
                        If Trim(dtInvPOItem.Rows(0).Item("Color")) <> "" Then strValue &= " (" & Trim(dtInvPOItem.Rows(0).Item("Color")) & ")"
                        ' ---------------------------------------------------------

                        ErrorCode2Msg("Could not Update the Detail record for " & strValue & "!")
                        Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetInvoicePOItemDetails() As Boolean
            Dim drDetail() As DataRow
            Dim arr(), arrRow() As String
            Dim intCounter As Integer

            If Trim(Request("hdInvPOItemDtl")) = "" Then Return False
            arrRow = Split(Request("hdInvPOItemDtl"), "|~!")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 7 Then ReDim Preserve arr(6)
                drDetail = dtInvPOItem.Select("POItemDtlID='" & Trim(arr(0)) & "' ")

                If drDetail.Length > 0 Then
                    If drDetail(0).Item("DBKCommodityID") <> Trim(arr(1)) _
                            Or drDetail(0).Item("DBKSrNo") <> Trim(arr(2)) _
                            Or drDetail(0).Item("DBKPage") <> Val(arr(3)) _
                            Or drDetail(0).Item("DBKRate") <> Val(arr(4)) _
                            Or drDetail(0).Item("DBKCommodityDescr") <> Trim(arr(5)) _
                            Or drDetail(0).Item("TaxPage") <> Val(arr(6)) Then

                        drDetail(0).Item("DBKCommodityID") = Trim(arr(1))
                        drDetail(0).Item("DBKSrNo") = Trim(arr(2))
                        drDetail(0).Item("DBKPage") = Val(arr(3))
                        drDetail(0).Item("DBKRate") = Val(arr(4))
                        drDetail(0).Item("DBKCommodityDescr") = Trim(arr(5))
                        drDetail(0).Item("TaxPage") = Val(arr(6))
                        drDetail(0).Item("DBKDetailDirty") = 1
                        GetInvoicePOItemDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#End Region
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------


            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('INVOICEDBKENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            


            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class

End Namespace
