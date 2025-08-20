Namespace BuyerEaseBH

    Partial Class AssoInvPackEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As DataSet
        Public dtHdr, dtInvPOItem As DataTable
        Public strOptionID, strInvPackHdrID, strAuditLog, strRemoveStatus As String
        Public intMode, intDtFormat, intPOTypeID, intSaveSuccess, intSailedout As Integer
        Public IsPOApprovalEnabled, blnGMaxModification As Boolean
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
            strInvPackHdrID = Trim(Request("InvPackHdrID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            blnGMaxModification = CommonFxn.GetValidationValue(97) > 0 'Added By Deepak For GMax Qty Wise Price Hide
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
            Me.Title = "Packing Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            ' ================= Load Header ==================================================================== 
            strQry = " Select Inv.pRowID As InvID, Inv.POType, Inv.InvNo, Inv.InvDt, Inv.Status, ISNULL(Inv.AWBNo,'') As AWBNo, " & _
                " Inv.GoodRecDt, Inv.DcoumentRecDt, Inv.ETD, Inv.ExFactoryDt, " & _
                " ISNULL(Inv.LRID, '') as LRID, ISNULL(umLR.UserName,'') as LRName, " & _
                " Inv.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " Inv.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(Inv.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " " & _
                " Inv.BoxDimnUnit, iPack.pRowID As InvPackHdrID, iPack.SeqNo, " & _
                " iPack.CarDemLength, iPack.CarDemWidth, iPack.CarDemheight, " & _
                " iPack.NoOfCarton, iPack.CBMPerCarton, iPack.GrossWtPerCarton, iPack.NetWtPerCarton, " & _
                " iPack.PerCartonSeries, iPack.PerCartonSeries1, iPack.PerCartonSeries2, "

            If CommonFxn.User.ContactType = 1 Then      ' Customer
                strQry &= " (Case ISNULL(Inv.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then  ' Vendor
                strQry &= " (Case ISNULL(Inv.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '00' Else '-1' End) As TeamMode, "
            Else
                strQry &= " ISNULL((" & POFxn.GetLRTeamMode("Inv", CommonFxn.User.ID) & "),'-1') As TeamMode, "
            End If

            strQry &= " DateAdd(ss," & CommonFxn.User.TimeDiff & ",iPack.recAddDt) As recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",iPack.recDt) As recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName " & _
                " From VendorInvPack iPack " & _
                " Inner Join VendorInvHdr Inv On Inv.pRowID = iPack.InvHdrID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = Inv.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = Inv.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = Inv.CompanyID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = Inv.LRID " & _
                " Left Join UserMaster um On um.pUserID = iPack.recUser " & _
                " Left Join UserMaster Addum On Addum.pUserID = iPack.recAddUser " & _
                " Where iPack.pRowID = '" & strInvPackHdrID & "'"

            If CommonFxn.User.ContactType > 0 Then
                strQry &= " And " & IIf(CommonFxn.User.ContactType = 2, "Inv.VendorID", "Inv.CustomerID") _
                    & " = '" & CommonFxn.User.ContactID & "' "
                If CommonFxn.User.ContactType = 2 Then strQry &= " And Convert(int, Inv.POType) <> 41 "
                'If Trim(CommonFxn.User.AssoContactID) <> "" Then
                '    strQry &= " And INV.pRowID in (Select InvDtl.InvHdrID From VendorInvPODtl InvDtl " & _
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
            '-------------------------------------------------------------------------

            '----- Parse PO Type & Packing Mode -------------------------------
            ' Shipper Mode = 1 - Vendor; 2 - Company; 3 - Vendor UNION Company
            intPOTypeID = Val(dtHdr.Rows(0).Item("POType"))
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(intPOTypeID > 50, "31", "21") & "~08")) > 0
            '------------------------------------------------------------------

            ''-- Audit Trail -----------------------------------------------------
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
            strQry = " Select InvItem.pRowID As InvPOItemDtlID, ISNULL(VendorInvPOSizeDtl.pRowID,'') As VendorInvPOSizeDtlRowID, " & _
                " ISNULL(VendorInvPOSizeDtl.ShippedQty,InvItem.ShippedQty) As InvoicedQty, " & _
                " " & _
                " ISNULL(POHdr.pRowID,'') as POID, " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " ISNULL(POHdr.IIPoNo,'') AS IIPoNo, POHdr.Status as POStatus, POItemHdr.Status as ItemStatus, POHdr.OrderType, " & _
                " POItemStatus = dbo.fnPOItemStatus(POHdr.Status, POItemHdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                " ISNULL(gdPOLevel.MainDescr,'') As POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr, " & _
                " ISNULL(POItemHdr.pRowID,'') As POItemHdrID, ISNULL(POItemHdr.ItemID,'') As ItemID, " & _
                " ISNULL(SetItem.ItemNo,'') As ItemNo, ISNULL(SetItem.ItemDescr,'') As ItemDescr, ISNULL(POItemHdr.ItemSet,'') As ItemSet, " & _
                " ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef,  ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef,  ISNULL(POItemHdr.UPCNo,'') As UPCNo, " & _
                " ISNULL(POItemHdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(POItemHdr.SizeGroupID,'') as SizeGroupID, " & _
                " ISNULL(POItemHdr.ColorID,'') as ColorID, ISNULL(GenColor.MainDescr,'') as Color, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, POItemHdr.InDCDate, POItemHdr.InStoreDate, " & _
                " ISNULL(VendorInvPOSizeDtl.SizeID,'') As SizeID, ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As SizeDescr, " & _
                " " & _
                " ISNULL((Select Sum(POItemDtl.QtySet) From POItemDtl Where POItemDtl.POItemHdrID = POItemHdr.pRowID),1) As IsSet, " & _
                " " & _
                " ISNULL((Select SUM(AnyPackDtl.QtyPerCarton*AnyPackHdr.NoofCarton) From VendorInvPack AnyPackHdr " & _
                "           Inner Join VendorInvPackPOItemDtl AnyPackDtl on AnyPackDtl.InvPackHdrID = AnyPackHdr.pRowID " & _
                "               And AnyPackDtl.InvPOItemDtlID = InvItem.pRowID And ISNULL(AnyPackDtl.InvPOSizeDtlID,'') = ISNULL(VendorInvPOSizeDtl.pRowID,'') " & _
                "           Where AnyPackHdr.InvHdrID = InvItem.InvHdrID And AnyPackHdr.pRowID <> '" & dtHdr.Rows(0).Item("InvPackHdrID") & "'),0) As PackedTD, " & _
                " " & _
                " ISNULL(thisPack.pRowID,'') As VendorInvPackPOItemDtlRowID, ISNULL(thisPack.QtyPerCarton,0) As QtyPerCarton,Isnull(thisPack.ColorID,'') as PackColorId,Isnull((Select Top 1 MainDescr from GenMst where pGenRowID=Isnull(thisPack.ColorID,'')),'') as PackColor   " & _
                " From VendorInvPODtl InvItem " & _
                " Inner Join VendorInvHdr On VendorInvHdr.pRowID = InvItem.InvHdrID " & _
                " Inner Join POItemHdr On POItemHdr.pRowID = InvItem.POItemHdrID " & _
                " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " Left Join ItemMst SetItem On SetItem.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst GenColor On GenColor.pGenRowID = POItemHdr.ColorID and GenColor.GenID = '010' " & _
                " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = POHdr.POLevelID " & _
                " Left Join GenMst GenPrjName On GenPrjName.pGenRowID = POHdr.ProjectName " & _
                " Left Join GenMst GenPOCatg On GenPOCatg.pGenRowID = POHdr.POCatgID " & _
                " " & _
                " Left Join VendorInvPOSizeDtl On VendorInvPOSizeDtl.InvPODtlID = InvItem.pRowID " & _
                " Left join GenSizeGroupMst On GenSizeGroupMst.pRowID = VendorInvPOSizeDtl.SizeID " & _
                " " & _
                " Left Join VendorInvPackPOItemDtl thisPack on thisPack.InvPackHdrID = '" & dtHdr.Rows(0).Item("InvPackHdrID") & "' " & _
                " 	        And thisPack.InvPOItemDtlID = InvItem.pRowID And ISNULL(thisPack.InvPOSizeDtlID,'') = ISNULL(VendorInvPOSizeDtl.pRowID,'') " & _
                " Where InvItem.InvHdrID = '" & dtHdr.Rows(0).Item("InvID") & "' "

            strQry = " Select t.InvPOItemDtlID, t.VendorInvPOSizeDtlRowID, t.InvoicedQty, " & _
                " t.POID, t.BuyerPONo, t.IIPoNo, t.POStatus, t.ItemStatus, t.OrderType, t.POItemStatus, t.POLevelDescr, t.ProjectNameDescr, t.POCategoryDescr, " & _
                " t.POItemHdrID, t.ItemID, t.ItemNo, t.ItemDescr, t.ItemSet, " & _
                " t.CustomerItemRef,  t.VendorItemRef, t.UPCNo, t.CustomerItemDescr, t.SizeGroupID, " & _
                " t.DeliveryDt, t.ConfirmDelDt, t.ExFactory, t.ExtendedDt, t.InDCDate, t.InStoreDate, " & _
                " t.ColorID, t.Color, t.SizeID, t.SizeDescr, " & _
                " t.IsSet, t.PackedTD, t.VendorInvPackPOItemDtlRowID, t.QtyPerCarton,t.PackColor,t.PackColorId " & _
                " From (" & strQry & ") t " & _
                " Where t.InvoicedQty > t.PackedTD " & _
                " Order by t.POID, t.InvPOItemDtlID, t.VendorInvPOSizeDtlRowID "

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

            Dim j, intWidth, intColSpan, Colorcount As Integer
            Dim strValue, strTooltip, strPORef, strItemRef, strItemBody, strLastPOID, strLastPOItemHdrID As String
            Dim blnPORepeat, blnPOItemRepeat, blnHasSize, blnHasSet, blnShowSetDetails, blnPOSelected, blnPOItemSelected As Boolean
            Dim dblPacked, dblBalance As Double
            Colorcount = 0
            blnHasSet = dtInvPOItem.Select("IsSet > 1").Length > 0
            blnShowSetDetails = blnHasSet And Val(CommonFxn.User.UserPreferences.Item("HideSetDetails")) = 0
            ' == Put Table Title ======================================================================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            Response.Write("<tr height='20'>")
            Response.Write("<td nowrap class='BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold SmallCaps' align='left' colspan='17'>")
            Response.Write("&nbsp;Item Details&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            ' == Put Column Heading ===================================================================================
            Response.Write("<tr>")
            Response.Write("<td width='2%' " & IIf(blnShowSetDetails, "rowspan='2'", "") & " nowrap valign=middle align=center class='silver BorderLeftSilver BorderTopSilver BorderRightWhite Bold XXSmall '>Sr.<br />No.</td>")
            Response.Write("<td width='10%' " & IIf(blnShowSetDetails, "rowspan='2'", "") & " colspan='2' nowrap valign=middle align=center class='silver BorderTopSilver BorderRightWhite Bold XXSmall'>PO No.</td>")
            Response.Write("<td " & IIf(blnHasSet, "width='52%' colspan='6'", "width='58%' colspan='9'") & "' nowrap valign=middle align=center class='silver BorderTopSilver " & IIf(blnHasSet, "", "BorderRightWhite") & " Bold XXSmall'>Item Reference</td>")
            If blnHasSet Then
                Response.Write("<td width='6%' colspan='3' nowrap valign=middle align=right class='silver BorderTopSilver BorderRightWhite Bold XXSmall'>")
                Response.Write("<a class='AncHomePage NinePX' href='javascript:HideSetDetails()'>" & IIf(CommonFxn.User.UserPreferences.Item("HideSetDetails") = 1, "Show", "Hide") & " Set Details</a>")
                Response.Write("&nbsp;</td>")
            End If

            Response.Write("<td width='6%' " & IIf(blnShowSetDetails, "rowspan='2'", "") & " nowrap valign=middle align=center class='silver BorderTopSilver BorderRightWhite Bold XXSmall'>Invoiced<br />Qty</td>")
            Response.Write("<td width='6%' " & IIf(blnShowSetDetails, "rowspan='2'", "") & " nowrap valign=middle align=center class='silver BorderTopSilver BorderRightWhite Bold XXSmall'>Already<br />Packed</td>")
            Response.Write("<td width='6%' " & IIf(blnShowSetDetails, "rowspan='2'", "") & " nowrap valign=middle align=center class='silver BorderTopSilver BorderRightWhite Bold XXSmall'>Pack per<br />Carton</td>")
            Response.Write("<td width='6%' " & IIf(blnShowSetDetails, "rowspan='2'", "") & " nowrap valign=middle align=center class='silver BorderTopSilver BorderRightWhite Bold XXSmall'>Total Qty<br />Packed</td>")
            Response.Write("<td width='6%' " & IIf(blnShowSetDetails, "rowspan='2'", "") & " nowrap valign=middle align=center class='silver BorderTopSilver BorderRightSilver Bold XXSmall'>Balance<br />to Pack</td>")
            Response.Write("</tr>")
            If blnShowSetDetails Then
                Response.Write("<tr>")
                Response.Write("<td width='52%' colspan='6' nowrap valign=middle align=center class='silver BorderRightWhite Bold NinePX'>&nbsp;</td>")
                Response.Write("<td width='2%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold NinePX'>per<br />Set</td>")
                Response.Write("<td width='2%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold NinePX'>per<br />Pack</td>")
                Response.Write("<td width='2%' nowrap valign=middle align=center class='silver BorderTopWhite BorderRightWhite Bold NinePX'>Total<br />Packed</td>")
                Response.Write("</tr>")
            End If
            ' =========================================================================================================

            strLastPOID = "" : strLastPOItemHdrID = ""
            For j = 0 To dtInvPOItem.Rows.Count - 1

                blnPORepeat = dtInvPOItem.Rows(j).Item("POID") = strLastPOID
                blnPOItemRepeat = dtInvPOItem.Rows(j).Item("POItemHdrID") = strLastPOItemHdrID
                blnHasSize = Trim(dtInvPOItem.Rows(j).Item("VendorInvPOSizeDtlRowID")) <> ""

                blnPOSelected = dtInvPOItem.Select("POID = '" & dtInvPOItem.Rows(j).Item("POID") & "' And QtyPerCarton > 0").Length > 0
                blnPOItemSelected = dtInvPOItem.Select("POItemHdrID = '" & dtInvPOItem.Rows(j).Item("POItemHdrID") & "' And QtyPerCarton > 0").Length > 0
                dblPacked = dtInvPOItem.Rows(j).Item("QtyPerCarton") * dtHdr.Rows(0).Item("NoofCarton")
                dblBalance = dtInvPOItem.Rows(j).Item("InvoicedQty") - dtInvPOItem.Rows(j).Item("PackedTD") - dblPacked
                ' ------ Build PO Ref -----------------------
                strPORef = IIf(Trim(dtInvPOItem.Rows(j).Item("BuyerPONo")) = "", Trim(dtInvPOItem.Rows(j).Item("IIPONo")), Trim(dtInvPOItem.Rows(j).Item("BuyerPONo")))
                ' -------------------------------------------
                ' ------ Build Item Ref ---------------------
                strItemRef = ""
                If Trim(dtInvPOItem.Rows(j).Item("CustomerItemRef")) <> "" Then
                    strItemRef &= Trim(dtInvPOItem.Rows(j).Item("CustomerItemRef"))
                ElseIf Trim(dtInvPOItem.Rows(j).Item("ItemID")) = "" Then
                    strItemRef &= Trim(dtInvPOItem.Rows(j).Item("ItemSet"))
                Else
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItemRef &= Trim(dtInvPOItem.Rows(j).Item("ItemNo"))
                    Else
                        strItemRef &= FrontObject.removeZeros(dtInvPOItem.Rows(j).Item("ItemNo"), 2)
                    End If
                End If
                If Trim(dtInvPOItem.Rows(j).Item("Color")) <> "" Then strItemRef &= " (" & Trim(dtInvPOItem.Rows(j).Item("Color")) & ")"
                ' -------------------------------------------

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(dtInvPOItem.Rows(j).Item("BuyerPONo")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "76~31~16", "76~21~16"))) & " No.:</b> " & Replace(Trim(dtInvPOItem.Rows(j).Item("BuyerPONo")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "72~31~31", "72~21~21"))) & ":</b> " & Trim(dtInvPOItem.Rows(j).Item("IIPONO")) & "<br />"
                strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtInvPOItem.Rows(j).Item("POID")), 3) & "<br />"
                If Trim(dtInvPOItem.Rows(j).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtInvPOItem.Rows(j).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(dtInvPOItem.Rows(j).Item("ItemNo")), "'", "&#039;")
                Else
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtInvPOItem.Rows(j).Item("ItemNo")), 2)), "'", "&#039;")
                End If
                If Trim(dtInvPOItem.Rows(j).Item("Color")) <> "" Then strItemBody &= " (" & Replace(Trim(dtInvPOItem.Rows(j).Item("Color")), "'", "&#039;") & ")"
                strItemBody &= "<br />"
                If Trim(dtInvPOItem.Rows(j).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Customer Item Description:</b> " & Replace(Replace(Replace(Trim(dtInvPOItem.Rows(j).Item("CustomerItemDescr")), "'", "&#039;"), Chr(13), "<br />"), Chr(10), "") & "<br />"
                strItemBody &= "<br />"

                If dtInvPOItem.Rows(j).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtInvPOItem.Rows(j).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                If Trim(dtInvPOItem.Rows(j).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Trim(dtInvPOItem.Rows(j).Item("ProjectNameDescr")) & "<br />"
                If Trim(dtInvPOItem.Rows(j).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Trim(dtInvPOItem.Rows(j).Item("POLevelDescr")) & "<br />"
                If Trim(dtInvPOItem.Rows(j).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>Category:</b> " & Trim(dtInvPOItem.Rows(j).Item("POCategoryDescr")) & "<br />"
                If dtInvPOItem.Rows(j).Item("POStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>PO is " & IIf(dtInvPOItem.Rows(j).Item("POStatus") = "65", "Closed", IIf(dtInvPOItem.Rows(j).Item("POStatus") = "50", "Cancelled", IIf(dtInvPOItem.Rows(j).Item("POStatus") = "70", "Approved", IIf(dtInvPOItem.Rows(j).Item("POStatus") = "20", "On Hold", "In-progress")))) & "</b></span><br />"
                End If
                If dtInvPOItem.Rows(j).Item("ItemStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>Item is " & IIf(dtInvPOItem.Rows(j).Item("ItemStatus") = "65", "Closed", IIf(dtInvPOItem.Rows(j).Item("ItemStatus") = "50", "Cancelled", IIf(dtInvPOItem.Rows(j).Item("ItemStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
                End If
                strItemBody &= "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#039;") & " - " & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtInvPOItem.Rows(j).Item("POItemStatus") = 65, "Closed", IIf(dtInvPOItem.Rows(j).Item("POItemStatus") = 50, "Cancel", IIf(dtInvPOItem.Rows(j).Item("POItemStatus") = 20, "On Hold", IIf(dtInvPOItem.Rows(j).Item("POItemStatus") = 10, "Not Ready", "")))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td align='right' valign='top' nowrap class='BorderLeftSilver BorderRight " & IIf(blnPORepeat, "BorderTop ", "BorderTopSilver ") & " questext2 XXSmall'>")
                Response.Write("&nbsp;" & (j + 1) & ".&nbsp;")
                Response.Write("<input type='hidden' id='hdInvPOItemDtlID' name='hdInvPOItemDtlID' value='" & Trim(dtInvPOItem.Rows(j).Item("InvPOItemDtlID")) & "' />")
                Response.Write("<input type='hidden' id='hdInvoicePOSizeDtlRowID' name='hdInvoicePOSizeDtlRowID' value='" & Trim(dtInvPOItem.Rows(j).Item("VendorInvPOSizeDtlRowID")) & "' />")
                Response.Write("<input type='hidden' id='hdSizeID' name='hdSizeID' value='" & Trim(dtInvPOItem.Rows(j).Item("SizeID")) & "' />")
                Response.Write("<input type='hidden' id='hdPOID' name='hdPOID' value='" & Trim(dtInvPOItem.Rows(j).Item("POID")) & "' />")
                Response.Write("<input type='hidden' id='hdPOItemHdrID' name='hdPOItemHdrID' value='" & Trim(dtInvPOItem.Rows(j).Item("POItemHdrID")) & "' />")
                Response.Write("</td>")

                ' PO No.
                If intMode > 0 Then
                    Response.Write("<td width='2%' align='right' valign='top' nowrap class='" & IIf(blnPORepeat, "", "BorderTopSilver ") & "questext2 XXSmall'>")
                    Response.Write("&nbsp;<input type=checkbox id=chkPO name=chkPO value='1' onclick='CheckPO(" & j & ")' " & IIf(blnPOSelected, "checked", "") & " " & IIf(blnPORepeat, "style='visibility:hidden'", "") & " />")
                    Response.Write("</td>")
                End If

                Response.Write("<td " & strTooltip & " " & IIf(intMode > 0, "width='8%'", "width='10%' colspan='2'") & " align='left' valign='top' nowrap class='BorderRight " & IIf(blnPORepeat, "", "BorderTopSilver ") & "questext2 XXSmall'>")
                If Not blnPORepeat Then
                    strValue = IIf(InStr("__20__50__" & IIf(IsPOApprovalEnabled, "00__", ""), "_" & Format(Val(dtInvPOItem.Rows(j).Item("POStatus")), "00") & "_") > 0, "ErrorMessage", "questions")
                    Response.Write("<a href=javascript:CallForm('BPO','" & dtInvPOItem.Rows(j).Item("POID") & "') class='" & strValue & "'>")
                    Response.Write(strPORef & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Item Reference - Set
                If intMode > 0 Then
                    Response.Write("<td width='2%' align='right' valign='top' nowrap class='" & IIf(blnPOItemRepeat, "", "BorderTopSilver ") & "questext2 XXSmall'>")
                    '' Response.Write("&nbsp;<input type=checkbox id=chkPOItem name=chkPOItem value='1' onclick='CheckPOItem(" & j & ")' " & IIf(blnPOItemSelected, "checked", "") & " " & IIf(blnPOItemRepeat Or Not blnPOSelected Or dtInvPOItem.Rows.Count < 2, "style='visibility:hidden'", "") & " />")
                    Response.Write("&nbsp;<input type=checkbox id=chkPOItem name=chkPOItem value='1' onclick='CheckPOItem(" & j & ")' " & IIf(blnPOItemSelected, "checked", "") & " " & IIf(blnPOItemRepeat OrElse dtInvPOItem.Rows.Count < 2, "style='visibility:hidden'", "") & " />")
                    Response.Write("</td>")
                End If

                intWidth = IIf(blnHasSize, 34, 56)
                intColSpan = IIf(blnHasSize, 2, 8)
                If intMode = 0 Then intWidth += 2 : intColSpan += 1

                Response.Write("<td " & strTooltip & " width='" & intWidth & "%' colspan='" & IIf(blnGMaxModification And blnHasSize, (intColSpan - 1), intColSpan) & "' align='left' valign='top' class='BorderRight " & IIf(blnPOItemRepeat, " ", "BorderTopSilver ") & " questext2 XXSmall'>")
                If Not blnPOItemRepeat Then
                    strValue = IIf(InStr("__20__50__", "_" & Format(Val(dtInvPOItem.Rows(j).Item("ItemStatus")), "00") & "_") > 0, "ErrorMessage", "questions")
                    Response.Write("<a href=javascript:CallForm('POI','" & dtInvPOItem.Rows(j).Item("POID") & "','" & dtInvPOItem.Rows(j).Item("POItemHdrID") & "') class='" & strValue & "'>")
                    Response.Write(strItemRef & "</a>")
                End If
                If Not blnHasSize Then
                    Response.Write("<input type=checkbox id=chkPOItemSize name=chkPOItemSize value='1' onclick='CheckPOItemSize(" & j & ")' style='visibility:hidden' />")
                End If
                Response.Write("&nbsp;</td>")
                If blnGMaxModification And blnHasSize Then
                    Response.Write("<td " & strTooltip & " width='" & intWidth & "%'  align='left' valign='top' class='BorderRight " & IIf(blnPOItemRepeat, " ", "BorderTopSilver ") & " questext2 XXSmall'>")
                    If Not blnPOItemRepeat Then
                        Colorcount = Colorcount + 1
                        Response.Write("<input type='text' value='" & dtInvPOItem.Rows(j).Item("PackColor") & "' name='txtColor_" & Colorcount & "' id='txtColor_" & Colorcount & "' readonly class='InputNoBorder questext2' style='width:85%;' />")
                        Response.Write("<input type='hidden' value='" & dtInvPOItem.Rows(j).Item("PackColorId") & "' name='hdColor_" & Colorcount & "' id='hdColor_" & Colorcount & "' />")
                        If intMode > 0 Then
                            Dim strSearchon = "PoItemHdrID=" & dtInvPOItem.Rows(j).Item("POItemHdrID") & ""
                            Response.Write("<img style='cursor: pointer'  onclick=" + Chr(34) + "javaScript:OpenColorHelp('" & Colorcount & "','" & dtInvPOItem.Rows(j).Item("POItemHdrID") & "')" + Chr(34) + " alt='Select Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='25' />")
                        End If

                    End If
                    Response.Write("&nbsp;</td>")
                End If
                If blnHasSize Then ' Size Descr - Set
                    If intMode > 0 Then
                        Response.Write("<td width='2%' align='right' valign='top' nowrap class='" & IIf(blnPOItemRepeat, "BorderTop ", "BorderTopSilver ") & "questext2 XXSmall'>")
                        '' Response.Write("&nbsp;<input type=checkbox id=chkPOItemSize name=chkPOItemSize value='1' onclick='CheckPOItemSize(" & j & ")' " & IIf(dtInvPOItem.Rows(j).Item("QtyPerCarton") > 0, "checked", "") & " " & IIf(blnPOItemSelected And dtInvPOItem.Rows.Count > 1, "", "style='visibility:hidden'") & " />")
                        Response.Write("&nbsp;<input type=checkbox id=chkPOItemSize name=chkPOItemSize value='1' onclick='CheckPOItemSize(" & j & ")' " & IIf(dtInvPOItem.Rows(j).Item("QtyPerCarton") > 0, "checked", "") & " " & IIf(dtInvPOItem.Rows.Count > 1, "", "style='visibility:hidden'") & " />")
                        Response.Write("</td>")
                    End If
                    Response.Write("<td " & IIf(intMode > 0, "width='20%' colspan='5'", "width='22%' colspan='6'") & " " & strTooltip & " align='left' valign='top' class='BorderRight " & IIf(blnPOItemRepeat, "BorderTop ", "BorderTopSilver ") & " questext2 XXSmall'>")
                    Response.Write(Trim(dtInvPOItem.Rows(j).Item("SizeDescr")))
                    Response.Write("&nbsp;</td>")
                End If

                ' Invoiced Qty - Set
                Response.Write("<td width='6%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPOItemRepeat, "BorderTop ", "BorderTopSilver ") & " questext2 XXSmall'>")
                Response.Write("<input id='txtInvoicedQty' name='txtInvoicedQty' type='text' value='" & Format(dtInvPOItem.Rows(j).Item("InvoicedQty"), "##0.####") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right' />")
                Response.Write("</td>")

                ' Already Packed Qty - Set
                Response.Write("<td width='6%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPOItemRepeat, "BorderTop ", "BorderTopSilver ") & " questext2 XXSmall'>")
                Response.Write("<input id='txtPackedTD' name='txtPackedTD' type='text' value='" & Format(dtInvPOItem.Rows(j).Item("PackedTD"), "###.####") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right' />")
                Response.Write("</td>")

                ' Qty Per Carton - Set
                Response.Write("<td width='6%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPOItemRepeat, "BorderTop ", "BorderTopSilver ") & " questext2 XXSmall" & IIf(intMode > 0, " yellow", "") & "'>")
                Response.Write("<input id='txtQtyPerCarton' name='txtQtyPerCarton' type='text' value='" & Format(dtInvPOItem.Rows(j).Item("QtyPerCarton"), "##0.####") & "' " & IIf(intMode > 0, "onchange='CalcQtyPerCarton(" & j & ")'", "readonly") & " class='" & IIf(intMode > 0, "InputBorder yellow", "InputNoBorder") & " questext2 XXSmall' style='width:100%; text-align:Right;" & IIf(dtInvPOItem.Rows(j).Item("QtyPerCarton"), "", "visibility:hidden") & "' />")
                Response.Write("</td>")

                ' Total Packed - Set
                Response.Write("<td width='6%' align='right' valign='top' nowrap class='BorderRight " & IIf(blnPOItemRepeat, "BorderTop ", "BorderTopSilver ") & " questext2 XXSmall'>")
                Response.Write("<input id='txtPackedQty' name='txtPackedQty' type='text' value='" & Format(dblPacked, "##0.####") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right;" & IIf(dtInvPOItem.Rows(j).Item("QtyPerCarton"), "", "visibility:hidden") & "' />")
                Response.Write("</td>")

                ' Balance to Pack - Set
                Response.Write("<td width='6%' align='right' valign='top' nowrap class='BorderRightSilver " & IIf(blnPOItemRepeat, "BorderTop ", "BorderTopSilver ") & " questext2 XXSmall'>")
                Response.Write("<input id='txtBalanceQty' name='txtBalanceQty' type='text' value='" & Format(dblBalance, "###.####") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right;" & IIf(dtInvPOItem.Rows(j).Item("QtyPerCarton"), "", "visibility:hidden") & "' />")
                Response.Write("</td>")

                Response.Write("</tr>")
                ' ----------------------------------------------------------------------------

                If blnShowSetDetails Then DisplayPOItemDetail(dtInvPOItem.Rows(j), j)

                strLastPOID = dtInvPOItem.Rows(j).Item("POID")
                strLastPOItemHdrID = dtInvPOItem.Rows(j).Item("POItemHdrID")
            Next
            ' --------------------------------------------------------------------------
            Response.Write("<tr><td class='NinePX BorderTopSilver' colspan='17'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
        Private Sub DisplayPOItemDetail(ByVal drSetDtl As DataRow, ByVal intItemHdrIndex As Integer)
            If drSetDtl.Item("IsSet") < 2 Then Exit Sub

            Dim k As Integer
            Dim strSQL, strItemDescr As String
            Dim blnSetHasSize As Boolean
            Dim dtSetDtl As DataTable
            blnSetHasSize = Trim(drSetDtl.Item("VendorInvPOSizeDtlRowID")) <> ""

            ' -------- Load PO Item Details ----------------------------------------------
            strSQL = " Select POItemDtl.pRowID, POItemDtl.QtySet as QtySet, POItemDtl.OrderQty, " & _
                " ISNULL(POItemDtl.ItemID,'') As ItemID, ISNULL(Itm.ItemNo,'') As ItemNo, ISNULL(Itm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(POItemDtl.ColorID,'') As ColorID, ISNULL(hdDtlColor.MainDescr,'') As ColorDescr, " & _
                " ISNULL(ItemSizeID,'') As ItemSizeID, ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As SizeDescr, 0 as recDirty " & _
                " From POItemDtl " & _
                " Inner Join ItemMst Itm On Itm.pRowID = POItemDtl.ItemID " & _
                " Left join GenMst hdDtlColor On hdDtlColor.pGenRowID = POItemDtl.ColorID And hdDtlColor.GenID = '010' " & _
                " Left join POItemDtlSizeDtl On POItemDtlSizeDtl.POItemHdrID = POItemDtl.POItemHdrID And POItemDtlSizeDtl.POItemDtlID = POItemDtl.pRowID " & _
                "           And ISNULL(POItemDtlSizeDtl.SetSizeID,'') = '" & Trim(drSetDtl.Item("SizeID")) & "' " & _
                " Left join GenSizeGroupMst On GenSizeGroupMst.pRowID = POItemDtlSizeDtl.ItemSizeID " & _
                " Where POItemDtl.POItemHdrID = '" & drSetDtl.Item("POItemHdrID") & "' "
            Dataset = CommonFxn.GetData(strSQL)
            dtSetDtl = Dataset.Tables(0)
            ' ----------------------------------------------------------------------------

            ' -------- Display PO Item Details -------------------------------------------
            For k = 0 To dtSetDtl.Rows.Count - 1
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemDescr = Trim(dtSetDtl.Rows(k).Item("ItemNo"))
                Else
                    strItemDescr = FrontObject.removeZeros(dtSetDtl.Rows(k).Item("ItemNo"), 2)
                End If
                If Trim(dtSetDtl.Rows(k).Item("ColorDescr")) <> "" Then strItemDescr &= " (" & Trim(dtSetDtl.Rows(k).Item("ColorDescr")) & ")"
                If Trim(dtSetDtl.Rows(k).Item("SizeDescr")) <> "" Then strItemDescr &= " - " & Trim(dtSetDtl.Rows(k).Item("SizeDescr"))


                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td align='right' valign='top' nowrap class='BorderLeftSilver BorderRight NinePX'>&nbsp;")
                Response.Write("<input id='txtSetQty" & intItemHdrIndex & "' name='txtSetQty" & intItemHdrIndex & "' type='hidden' value='" & Format(dtSetDtl.Rows(k).Item("QtySet"), "##0.####") & "' />")
                Response.Write("</td>")

                ' PO No.
                Response.Write("<td width='10%' colspan='2' align='right' valign='top' nowrap class='BorderRight NinePX'>&nbsp;</td>")

                ' Item Reference - Set
                If blnSetHasSize Then
                    Response.Write("<td width='36%' colspan='3' align='right' valign='top' nowrap class='BorderRight NinePX'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td width='4%' colspan='2' align='right' valign='top' nowrap class='BorderRight NinePX'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td width='12%' align='left' valign='top' class='BorderRight BorderTop NinePX'>" & strItemDescr & "&nbsp;</td>")
                Else
                    Response.Write("<td width='4%' colspan='2' align='right' valign='top' nowrap class='NinePX'>&nbsp;&nbsp;&nbsp;</td>")
                    Response.Write("<td width='48%' colspan='4' align='left' valign='top' class='BorderLeft BorderRight BorderTop NinePX'>" & strItemDescr & "&nbsp;</td>")
                End If

                ' Qty Per Set - Item
                Response.Write("<td width='2%' align='right' valign='top' nowrap class='BorderRight BorderTop NinePX'>")
                Response.Write("" & Format(dtSetDtl.Rows(k).Item("QtySet"), "##0.####") & "")
                Response.Write("<input id='txtSetQty' name='txtSetQty' type='hidden' value='" & Format(dtSetDtl.Rows(k).Item("QtySet"), "##0.####") & "' ")
                Response.Write("&nbsp;</td>")

                ' Qty Per Carton - Item
                Response.Write("<td width='2%' align='right' valign='top' nowrap class='BorderRight BorderTop NinePX' id='tdQtyPackedPerCarton" & intItemHdrIndex & "'>")
                If dtSetDtl.Rows(k).Item("QtySet") * drSetDtl.Item("QtyPerCarton") > 0 Then
                    Response.Write("" & Format(dtSetDtl.Rows(k).Item("QtySet") * drSetDtl.Item("QtyPerCarton"), "##0.####") & "")
                End If
                Response.Write("&nbsp;</td>")

                ' Total Packed - Item
                Response.Write("<td width='2%' align='right' valign='top' nowrap class='BorderRight BorderTop NinePX' id='tdTotalQtyPacked" & intItemHdrIndex & "'>")
                If dtSetDtl.Rows(k).Item("QtySet") * drSetDtl.Item("QtyPerCarton") * dtHdr.Rows(0).Item("NoOfCarton") > 0 Then
                    Response.Write("" & Format(dtSetDtl.Rows(k).Item("QtySet") * drSetDtl.Item("QtyPerCarton") * dtHdr.Rows(0).Item("NoOfCarton"), "##0.####") & "")
                End If
                Response.Write("&nbsp;</td>")

                ' Invoiced Qty - Set
                Response.Write("<td width='6%' align='right' valign='top' nowrap class='BorderRight NinePX'>&nbsp;</td>")

                ' Already Packed Qty - Set
                Response.Write("<td width='6%' align='right' valign='top' nowrap class='BorderRight NinePX'>&nbsp;</td>")

                ' Qty Per Carton - Set
                Response.Write("<td width='6%' align='right' valign='top' nowrap class='BorderRight NinePX" & IIf(intMode > 0, " yellow", "") & "'>&nbsp;</td>")

                ' Total Packed - Set
                Response.Write("<td width='6%' align='right' valign='top' nowrap class='BorderRight NinePX'>&nbsp;</td>")

                ' Balance to Pack - Set
                Response.Write("<td width='6%' align='right' valign='top' nowrap class='BorderRightSilver NinePX'>&nbsp;</td>")

                Response.Write("</tr>")
                ' ----------------------------------------------------------------------------

            Next
            ' --------------------------------------------------------------------------

        End Sub

#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim blnCartonDtlDirty As Boolean

            ' -- Change Set Details' View -----------------------------
            If Val(Request("hdHideSetDetails")) > 0 Then
                ' Set User Preferences
                FrontObject.SetCollection(CommonFxn.User.UserPreferences, IIf(CommonFxn.User.UserPreferences.Item("HideSetDetails") = 1, 0, 1), "HideSetDetails")
                CommonFxn.ExecuteQuery("Update UserMaster set HideSetDetails = " & CommonFxn.User.UserPreferences.Item("HideSetDetails") & " Where pUserID = '" & CommonFxn.User.ID & "' ")
            End If
            '----------------------------------------------------------

            ' -- Get Form Values to Datatables ------------------------
            blnCartonDtlDirty = GetInvoicePOItemDetails()
            '----------------------------------------------------------

            ' -- Begin Trans -------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            '-- Save Carton Detail Information ------------------------
            If blnCartonDtlDirty Then
                If Not SaveInvoicePOItemDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            '-- End Carton Detail -------------------------------------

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

#Region " Get & Save Packing Details "
        Private Function SaveInvoicePOItemDetails() As Boolean
            Dim i As Integer
            Dim strQry, strNewID, strValue As String
            For i = 0 To dtInvPOItem.Rows.Count - 1
                strValue = IIf(Trim(dtInvPOItem.Rows(i).Item("BuyerPONo")) = "", Trim(dtInvPOItem.Rows(i).Item("IIPONo")), Trim(dtInvPOItem.Rows(i).Item("BuyerPONo"))) & " - "
                If Trim(dtInvPOItem.Rows(0).Item("CustomerItemRef")) <> "" Then
                    strValue &= Trim(dtInvPOItem.Rows(0).Item("CustomerItemRef"))
                ElseIf Trim(dtInvPOItem.Rows(0).Item("ItemID")) = "" Then
                    strValue &= Trim(dtInvPOItem.Rows(0).Item("ItemSet"))
                Else
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strValue &= Trim(dtInvPOItem.Rows(0).Item("ItemNo"))
                    Else
                        strValue &= FrontObject.removeZeros(dtInvPOItem.Rows(0).Item("ItemNo"), 2)
                    End If
                End If
                If Trim(dtInvPOItem.Rows(0).Item("Color")) <> "" Then strValue &= " (" & Trim(dtInvPOItem.Rows(0).Item("Color")) & ")"

                If Trim(dtInvPOItem.Rows(i).Item("VendorInvPackPOItemDtlRowID")) = "" Then 'Insert
                    If Val(dtInvPOItem.Rows(i).Item("QtyPerCarton")) > 0 Then ' Insert Or Update
                        strNewID = CommonFxn.GenerateNewID("VendorInvPackPOItemDtl")
                        strQry = "Insert Into VendorInvPackPOItemDtl ( pRowID, LocID, " & _
                            " InvPackHdrID, InvPOItemDtlID, InvPOSizeDtlID, QtyPerCarton, " & _
                            " recEnable, recDirty, recAddUser, recUser,ColorID) " & _
                            " values ( '" & strNewID & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(dtHdr.Rows(0).Item("InvPackHdrID")) & "', " & _
                            " '" & Trim(dtInvPOItem.Rows(i).Item("InvPOItemDtlID")) & "', " & _
                            " " & IIf(Trim(dtInvPOItem.Rows(i).Item("VendorInvPOSizeDtlRowID")) = "", "null", "'" & Trim(dtInvPOItem.Rows(i).Item("VendorInvPOSizeDtlRowID")) & "'") & ", " & _
                            " " & Val(dtInvPOItem.Rows(i).Item("QtyPerCarton")) & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "','" & Trim(dtInvPOItem.Rows(i).Item("PackColorId")) & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not insert the Detail record for " & strValue & "!")
                            Return False
                        End If
                    End If
                Else
                    If Val(dtInvPOItem.Rows(i).Item("QtyPerCarton")) > 0 Then 'Insert or Update
                        strQry = "Update VendorInvPackPOItemDtl set " & _
                            " QtyPerCarton = " & Val(dtInvPOItem.Rows(i).Item("QtyPerCarton")) & ", " & _
                            " recDirty=1, recDt=getdate(), recUser = '" & CommonFxn.User.ID & "', " & _
                            " ColorID='" & Trim(dtInvPOItem.Rows(i).Item("PackColorId")) & "'" & _
                            " Where pRowID = '" & dtInvPOItem.Rows(i).Item("VendorInvPackPOItemDtlRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Update the Detail record for " & strValue & "!")
                            Return False
                        End If
                    Else
                        strQry = "Delete VendorInvPackPOItemDtl " & _
                            " Where pRowID = '" & dtInvPOItem.Rows(i).Item("VendorInvPackPOItemDtlRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete the Detail record for " & strValue & "!")
                            Return False
                        End If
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
                If arr.Length < 3 Then ReDim Preserve arr(2)
                drDetail = dtInvPOItem.Select("InvPOItemDtlID='" & Trim(arr(0)) & "' And VendorInvPOSizeDtlRowID='" & Trim(arr(1)) & "' ")

                If drDetail.Length > 0 Then
                    If drDetail(0).Item("QtyPerCarton") <> Val(arr(2)) Or drDetail(0).Item("PackColorId") <> Trim(arr(3)) Then
                        drDetail(0).Item("QtyPerCarton") = Val(arr(2))
                        drDetail(0).Item("PackColorId") = Trim(arr(3))
                        GetInvoicePOItemDetails = True
                    End If
                End If
            Next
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
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('AssoInvPackEntry', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region

    End Class

End Namespace
