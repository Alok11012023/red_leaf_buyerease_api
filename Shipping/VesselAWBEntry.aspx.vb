Namespace BuyerEaseBH

    Partial Class VesselAWBEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As DataSet
        Public dtHdr, dtInvoiceDtl, dtCont As DataTable

        Public strOptionID, strVesselHdrID, strpRowID, strAuditLog, strInvoiceHdrID As String
        Public intMode, intDtFormat, intSaveSuccess, intSailedOut As Integer
        Public IsPOApprovalEnabled As Boolean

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
            strpRowID = Trim(Request("pRowID"))
            strVesselHdrID = Trim(Request("HdrID"))
            strInvoiceHdrID = Trim(Request("InvoiceHdrID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Trim(Request("hdRowID")) <> "" Then strpRowID = Trim(Request("hdRowID"))
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
            Me.Title = "" & IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "AWB Details", "BL Details")

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            ' ================= Load Header ==================================================================== 
            strQry = " Select ISNULL(VH.pRowID,'') as VesselRowID, ISNULL(VH.VesselDescr,'') as VesselDescr, " & _
                " ISNULL(VH.LRTeamID,'') as LRTeamID, ISNULL(shLR.UserName,'') as LR, " & _
                " ISNULL(VH.ShipViaID,'') as ShipViaID, ISNULL(GMShip.numVal1,0) as ShipMode, ISNULL(GMShip.MainDescr,0) as ShipModeDescr, " & _
                " ISNULL(VH.PortLoadingID,'') as PortLoadingID, ISNULL(GMLoad.MainDescr,'') as PortofLoading, " & _
                " ISNULL(VH.PortDischargeID,'') as PortDischargeID, ISNULL(GMDisc.MainDescr,'') as PortofDischarge, " & _
                " VH.ETD, VH.ETA, VH.ActETD, VH.ActETA, " & _
                " ISNULL(AWB.pRowID,'') as pRowID, ISNULL(AWB.AWBNo,'') as AWBNo, " & _
                " AWB.AWBDate, ISNULL(AWB.HAWBNo,'') as HAWBNo, " & _
                " ISNULL(AWB.CustomerID,'') as CustomerID, ISNULL(AWB.VendorID,'') as VendorID, " & _
                " ISNULL(Cust.DisplayName,'') as CustomerName, ISNULL(Cust.AssociateTypeID,'') as CustomerTypeID, " & _
                " ISNULL(Vendor.DisplayName,'') as VendorName, ISNULL(Vendor.AssociateTypeID,'') as VendorTypeID, " & _
                " ISNULL(AWB.AWBCarton,0) as AWBCarton, ISNULL(AWB.AWBVolume,0) as AWBVolume," & _
                " ISNULL(AWB.AWBGrossWt,0) as AWBGrossWt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",AWB.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",AWB.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(umAdd.UserName,'') As recAddUserName " & _
                " From VesselHeader VH " & _
                " Left join VesselAWBDtl AWB On AWB.VesselHdrID = VH.pRowID And AWB.pRowID = '" & strpRowID & "' "
            If CommonFxn.User.ContactType = 1 Then      ' Customer
                strQry &= " And AWB.CustomerID = '" & Trim(CommonFxn.User.ContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then  ' Vendor
                strQry &= " And AWB.VendorID = '" & Trim(CommonFxn.User.ContactID) & "' "
            End If
            strQry &= " Left join SubTeamHeader shLR On shLR.pRowID = VH.LRTeamID " & _
                " Left join GenMst GMShip On GMShip.GenID = '175' And GMShip.pGenRowID = VH.ShipViaID " & _
                " Left join GenMst GMLoad On GMLoad.GenID = '177' And GMLoad.pGenRowID = VH.PortLoadingID " & _
                " Left join GenMst GMDisc On GMDisc.GenID = '177' And GMDisc.pGenRowID = VH.PortDischargeID " & _
                " Left Join AssoHeader Cust on Cust.pRowID = AWB.CustomerID " & _
                " Left Join AssoHeader Vendor on Vendor.pRowID = AWB.VendorID " & _
                " Left outer join UserMaster um On um.pUserID = AWB.recUser " & _
                " Left outer join UserMaster umAdd On umAdd.pUserID = AWB.recAddUser " & _
                " Where VH.pRowID = '" & Trim(strVesselHdrID) & "' "

            Dataset = CommonFxn.GetData(strQry)
            dtHdr = Dataset.Tables(0)
            If dtHdr.Rows.Count < 1 Then Return False

            If Trim(dtHdr.Rows(0).Item("pRowID")) = "" Then
                intMode = 1
                If Trim(strInvoiceHdrID) <> "" Then
                    strQry = " Select Inv.POType, " & _
                        " ISNULL(Inv.CustomerID,'') As CustomerID, ISNULL(c.DisplayName,'') As CustomerName, " & _
                        " ISNULL(Inv.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                        " ISNULL(Inv.VendorID,'') As VendorID, ISNULL(v.DisplayName,'') As VendorName " & _
                        " From InvoiceHdr Inv " & _
                        " Left Join Assoheader c On c.pRowID = Inv.CustomerID " & _
                        " Left Join Assoheader v On v.pRowID = Inv.VendorID " & _
                        " Left Join Assoheader co On co.pRowID = Inv.CompanyID " & _
                        " Where Inv.pRowID = '" & Trim(strInvoiceHdrID) & "' "
                    Dataset = CommonFxn.GetData(strQry)
                    If Dataset.Tables(0).Rows.Count > 0 Then
                        If Val(Dataset.Tables(0).Rows(0).Item("POType")) > 50 Then
                            dtHdr.Rows(0).Item("CustomerID") = Dataset.Tables(0).Rows(0).Item("CompanyID")
                            dtHdr.Rows(0).Item("CustomerName") = Dataset.Tables(0).Rows(0).Item("CompanyName")
                            dtHdr.Rows(0).Item("CustomerTypeID") = "91"
                        Else
                            dtHdr.Rows(0).Item("CustomerID") = Dataset.Tables(0).Rows(0).Item("CustomerID")
                            dtHdr.Rows(0).Item("CustomerName") = Dataset.Tables(0).Rows(0).Item("CustomerName")
                            dtHdr.Rows(0).Item("CustomerTypeID") = "01"
                        End If

                        If Val(Dataset.Tables(0).Rows(0).Item("POType")) > 20 And Val(Dataset.Tables(0).Rows(0).Item("POType")) < 50 Then
                            dtHdr.Rows(0).Item("VendorID") = Dataset.Tables(0).Rows(0).Item("CompanyID")
                            dtHdr.Rows(0).Item("VendorName") = Dataset.Tables(0).Rows(0).Item("CompanyName")
                            dtHdr.Rows(0).Item("VendorTypeID") = "91"
                        Else
                            dtHdr.Rows(0).Item("VendorID") = Dataset.Tables(0).Rows(0).Item("VendorID")
                            dtHdr.Rows(0).Item("VendorName") = Dataset.Tables(0).Rows(0).Item("VendorName")
                            dtHdr.Rows(0).Item("VendorTypeID") = "02"
                        End If
                    End If
                End If
                If CommonFxn.User.ContactType = 1 Then      ' Customer
                    dtHdr.Rows(0).Item("CustomerID") = Trim(CommonFxn.User.ContactID)
                    dtHdr.Rows(0).Item("CustomerName") = Trim(CommonFxn.User.ContactName)
                    dtHdr.Rows(0).Item("CustomerTypeID") = "01"
                ElseIf CommonFxn.User.ContactType = 2 Then  ' Vendor
                    dtHdr.Rows(0).Item("VendorID") = Trim(CommonFxn.User.ContactID)
                    dtHdr.Rows(0).Item("VendorName") = Trim(CommonFxn.User.ContactName)
                    dtHdr.Rows(0).Item("VendorTypeID") = "02"
                End If
            Else
                intMode = 0
                ''-- Audit Trail -----------------------------------------------------
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recAddUserName"))
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                    strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                End If
            End If
            ' ================================================================================================== 

            '--- Set Mode ------------------------------------------------------------
            intSailedOut = IIf(IsDBNull(dtHdr.Rows(0).Item("ActETD")), 0, 1)
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            End If
            '-------------------------------------------------------------------------

            '--- If Sailed out, but adding an Invoice --------------------------------
            If Trim(strInvoiceHdrID) <> "" And Not IsDBNull(dtHdr.Rows(0).Item("ActETD")) Then
                strQry = " Update VesselHeader Set ActEtd=null " & _
                    " Where pRowID = '" & Trim(strVesselHdrID) & "' "
                If CommonFxn.ExecuteQuery(strQry) >= 0 Then
                    dtHdr.Rows(0).Item("ActETD") = DBNull.Value
                    intSailedOut = 0
                End If
            End If
            '-------------------------------------------------------------------------
            btnUpdate.Visible = intMode > 0 '' And intSailedOut = 0

            ' -- Load Invoice Details ------------------------------------------------
            strQry = " Select IHdr.pRowID, iHdr.POType, IHdr.InvNo, IHdr.InvDt, iHdr.vInvoiceValue, " & _
                " Currency = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                " IHdr.CartonSeries, IHdr.TotalNoCarton, IHdr.TotalCBM, IHdr.TotalGrossWt, " & _
                " ISNULL(IHdr.FCRNo,'') As FCRNo, IHdr.FCRDate, IHdr.SBNo, IHdr.SBDate, IHdr.SBRemarks, IHdr.EPCopyReceiptDate, " & _
                " IHdr.GSPCelarixSubmissionDate, " & _
                " ISNULL((Select Sum(ShippedQty) from InvoicePODtl " & _
                "       Where InvoicePODtl.InvHdrID=IHdr.pRowID),0) as NoOfPieces, " & _
                " ISNULL((Select Sum(vcd.NoOfCarton) From InvoicePack iPack " & _
                "       Inner join VesselContainerCartonsDtl vcd On vcd.InvoicePackRowID = ipack.prowid " & _
                " 	    Where iPack.InvhdrID = IHdr.pRowID),0) as LoadedCartons, " & _
                " ISNULL(IHdr.ShipVia,'') as ShipViaID, ISNULL(GMShip.MainDescr,'') as ShipViaDescr, " & _
                " ISNULL(IHdr.PortofLoading,'') as PortofLoadingID, ISNULL(GMLoad.MainDescr,'') as PortofLoadingDescr, " & _
                " ISNULL(IHdr.PortofDischarge,'') as PortofDischargeID, ISNULL(GMDisc.MainDescr,'') as PortofDischargeDescr, " & _
                " InsertFlag = (Case ISNULL(IHdr.AWBNo,'') When '' Then 0 Else 1 End) " & _
                " From InvoiceHdr IHdr " & _
                " Left Join GenMst GenC On GenC.pGenRowID = IHdr.CurrencyID " & _
                " Left join GenMst GMShip On GMShip.GenID = '175' And GMShip.pGenRowID = IHdr.ShipVia " & _
                " Left join GenMst GMLoad On GMLoad.GenID = '177' And GMLoad.pGenRowID = IHdr.PortofLoading " & _
                " Left join GenMst GMDisc On GMDisc.GenID = '177' And GMDisc.pGenRowID = IHdr.PortofDischarge " & _
                " Where IHdr.Status='20' " & _
                "           And (Case When Convert(int,iHdr.POType) > 50 Then IHdr.CompanyID Else IHdr.CustomerID End) = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                "           And (Case When Convert(int,iHdr.POType) < 20 Or Convert(int,iHdr.POType) > 50 Then IHdr.VendorID Else IHdr.CompanyID End) = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' "

            If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "041") Then ' Any LR Invoice 
                strQry &= " And IHdr.LRID " & IIf(Trim(dtHdr.Rows(0).Item("LRTeamID")) = "", "is null", " = '" & Trim(dtHdr.Rows(0).Item("LRTeamID")) & "'") & " "
            End If

            If intMode = 0 Or intSailedOut > 0 Then
                strQry &= " And (IHdr.AWBNo is not null And IHdr.AWBNo='" & Trim(dtHdr.Rows(0).Item("pRowID")) & "') "
            Else
                strQry &= " And (IHdr.AWBNo is null Or (IHdr.AWBNo is not null And IHdr.AWBNo='" & Trim(dtHdr.Rows(0).Item("pRowID")) & "') ) "
            End If
            strQry &= " Order by InsertFlag Desc, iHdr.InvDt, iHdr.InvNo "
            Dataset = CommonFxn.GetData(strQry)
            dtInvoiceDtl = Dataset.Tables(0)
            ' ---------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Fill Invoice Detail Grid "
        Public Sub FillInvoiceGrid()
            If Trim(dtHdr.Rows(0).Item("pRowID")) = "" Then Exit Sub

            ' == Put Table Title ======================================================================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            Response.Write("<tr height='20'>")
            Response.Write("<td nowrap colspan='21' align='left' class='BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold SmallCaps'>")
            Response.Write("&nbsp;Invoice Details&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            ' == Put Column Heading ===================================================================================
            Response.Write("<tr class='XXSmall Bold'>")
            Response.Write("<td nowrap valign=middle align=center colspan='3' class='silver bold XXSmall BorderLeftSilver BorderRightWhite BorderTopWhite'>Invoice</td>")
            Response.Write("<td nowrap valign=middle align=center colspan='6' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Logistics</td>")
            Response.Write("<td nowrap valign=middle align=center rowspan='2' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Invoice<br />Value</td>")
            Response.Write("<td nowrap valign=middle align=center colspan='3' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>FCR</td>")
            Response.Write("<td nowrap valign=middle align=center colspan='3' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Shipping Bill</td>")
            Response.Write("<td  valign=middle align=center rowspan='2' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~61~34")) & " </td>")
            Response.Write("<td  valign=middle align=center rowspan='2' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~61~35")) & "</td>")
            Response.Write("<td nowrap valign=middle align=center colspan='3' class='silver bold XXSmall BorderRightSilver BorderTopWhite'>Voyage</td>")
            Response.Write("</tr>")

            Response.Write("<tr class='XXSmall Bold'>")
            Response.Write("<td nowrap valign=middle align=center colspan='2' class='silver bold XXSmall BorderLeftSilver BorderRightWhite BorderTopWhite'>Number</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Date</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>No. of<br />Pieces</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Carton<br />Series</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>No. of<br />Cartons</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Cartons<br />Loaded</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>CBM</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Gross<br />Weight</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Number</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Date</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Number</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Date</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Remarks</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Ship<br />Via</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Port of<br />Loading</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightSilver BorderTopWhite'>Port of<br />Discharge</td>")
            Response.Write("</tr>")
            ' =========================================================================================================
            Dim intLoop, intPOCount As Integer
            Dim dblL0Invoices, dblL0NoOfPieces, dblL0TotalNoCarton, dblL0LoadedCartons, dblL0TotalCBM, dblL0TotalGrossWt As Double
            Dim strQry, strItemBody, strValue2, strTooltip, strPOID As String
            Dim blnIncludeInvoice As Boolean

            ' == Put Details ==========================================================================================
            dblL0Invoices = 0 : dblL0NoOfPieces = 0 : dblL0TotalNoCarton = 0 : dblL0LoadedCartons = 0 : dblL0TotalCBM = 0 : dblL0TotalGrossWt = 0
            For intLoop = 0 To dtInvoiceDtl.Rows.Count - 1

                ' -- Get PO Item Details --------------------------------------------
                strQry = " Select PO.pRowID as POID, Convert(int, PO.POType) As POTypeID, Dtl.pRowID, Dtl.ShippedQty, " & _
                " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(Hdr.ItemSet,'') As ItemSet, " & _
                    " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                    " ISNULL(PO.IIPONo,'') As IIPONo, " & _
                    " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                    " ISNULL(Hdr.ColorID,''), ISNULL(genClr.MainDescr,'') As ColorDescr, " & _
                    " UnitDescr = (Case When ISNULL(gdUnit.Abbrv,'') = '' Then ISNULL(gdUnit.MainDescr,'') Else ISNULL(gdUnit.Abbrv,'') End), " & _
                    " PO.Status As POStatus, Hdr.Status As POItemStatus " & _
                    " From InvoicePODtl Dtl " & _
                    " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.POItemHdrID   " & _
                    " Inner Join POHDR PO on PO.pRowID = Hdr.POID   " & _
                    " Left Join ItemMst DtlItm On DtlItm.pRowID = Hdr.ItemID  " & _
                    " Left join GenMst genClr On genClr.pGenRowID = Hdr.ColorID And genClr.GenID = '010' " & _
                    " Left join GenMst gdUnit On gdUnit.pGenRowID = Hdr.UnitID " & _
                    " Where Dtl.InvHdrID = '" & Trim(dtInvoiceDtl.Rows(intLoop).Item("pRowID")) & "' " & _
                    " Order by IIPONo, Dtl.pRowID "
                Dataset = CommonFxn.GetData(strQry)

                intPOCount = 0 : strPOID = "" : strItemBody = ""
                While intPOCount < Dataset.Tables(0).Rows.Count
                    strPOID = Trim(Dataset.Tables(0).Rows(intPOCount).Item("POID"))

                    If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                    strItemBody &= "<b>"
                    If Val(Dataset.Tables(0).Rows(intPOCount).Item("POStatus")) > 0 Then
                        strValue2 = FrontObject.PurchaseOrderStatus(Val(Dataset.Tables(0).Rows(intPOCount).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                        strItemBody &= "<span>" & strValue2 & "  &nbsp;</span>"
                    End If
                    If Trim(Dataset.Tables(0).Rows(intPOCount).Item("PONo")) <> "" Then
                        strItemBody &= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(Dataset.Tables(0).Rows(intPOCount).Item("POTypeID")) > 50, "76~31~16", "76~21~16"))) & " No.: " & Replace(Trim(Dataset.Tables(0).Rows(intPOCount).Item("PONo")), "'", "&#039;") & "<br />"
                    End If
                    strItemBody &= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(Dataset.Tables(0).Rows(intPOCount).Item("POTypeID")) > 50, "72~31~31", "72~21~21"))) & ": " & Trim(Dataset.Tables(0).Rows(intPOCount).Item("IIPONO")) & "<br />"
                    strItemBody &= "</b>"

                    Do While intPOCount < Dataset.Tables(0).Rows.Count
                        If strPOID <> Trim(Dataset.Tables(0).Rows(intPOCount).Item("POID")) Then Exit Do

                        If Dataset.Tables(0).Rows(intPOCount).Item("POItemStatus") > 0 Then
                            strValue2 = FrontObject.PurchaseOrderStatus(Val(Dataset.Tables(0).Rows(intPOCount).Item("POItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                            strItemBody &= "<span>" & strValue2 & "  &nbsp;</span>"
                        End If
                        strItemBody &= "<span class=XXSmall>" & _
                            IIf(Trim(Dataset.Tables(0).Rows(intPOCount).Item("CustomerItemRef")) <> "", Replace(Trim(Dataset.Tables(0).Rows(intPOCount).Item("CustomerItemRef")), "'", "&#39;"), IIf(Trim(Dataset.Tables(0).Rows(intPOCount).Item("ItemNo")) <> "", FrontObject.removeZeros(Dataset.Tables(0).Rows(intPOCount).Item("ItemNo"), 2), Trim(Dataset.Tables(0).Rows(intPOCount).Item("ItemSet"))))
                        If Trim(Dataset.Tables(0).Rows(intPOCount).Item("ColorDescr")) <> "" Then
                            strItemBody &= (" (" & Trim(Dataset.Tables(0).Rows(intPOCount).Item("ColorDescr")) & ") ")
                        End If
                        strItemBody &= "&nbsp;-&nbsp;" & Format(Dataset.Tables(0).Rows(intPOCount).Item("ShippedQty"), "##,##0") & ""
                        If Trim(Dataset.Tables(0).Rows(intPOCount).Item("UnitDescr")) <> "" Then
                            strItemBody &= "&nbsp;" & Trim(Dataset.Tables(0).Rows(intPOCount).Item("UnitDescr")) & " "
                        End If
                        strItemBody &= "<br /></span>"

                        intPOCount += 1
                    Loop
                End While

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(dtInvoiceDtl.Rows(intLoop).Item("InvNo")), "'", "&#39;") & "&nbsp;" & "] " _
                        & "body=[" & strItemBody & "]'"
                End If
                ' -------------------------------------------------------------------

                ' -------------------------------------------------------------------
                If intMode = 0 Or intSailedOut > 0 _
                        Or dtInvoiceDtl.Rows(intLoop).Item("LoadedCartons") > 0 _
                        Or Trim(dtInvoiceDtl.Rows(intLoop).Item("ShipViaID")) <> Trim(dtHdr.Rows(0).Item("ShipViaID")) Then
                    ' Or Trim(dtInvoiceDtl.Rows(intLoop).Item("PortofLoadingID")) <> Trim(dtHdr.Rows(0).Item("PortLoadingID")) _
                    ' Or Trim(dtInvoiceDtl.Rows(intLoop).Item("PortofDischargeID")) <> Trim(dtHdr.Rows(0).Item("PortDischargeID")) Then
                    blnIncludeInvoice = False
                Else
                    blnIncludeInvoice = True
                End If
                If dtInvoiceDtl.Rows(intLoop).Item("InsertFlag") > 0 Then
                    dblL0Invoices += 1
                    dblL0NoOfPieces += dtInvoiceDtl.Rows(intLoop).Item("NoOfPieces")
                    dblL0TotalNoCarton += dtInvoiceDtl.Rows(intLoop).Item("TotalNoCarton")
                    dblL0LoadedCartons += dtInvoiceDtl.Rows(intLoop).Item("LoadedCartons")
                    dblL0TotalCBM += dtInvoiceDtl.Rows(intLoop).Item("TotalCBM")
                    dblL0TotalGrossWt += dtInvoiceDtl.Rows(intLoop).Item("TotalGrossWt")
                End If
                ' -------------------------------------------------------------------

                Response.Write("<tr>")

                ' Include Checkbox
                Response.Write("<td width='1%' nowrap align='right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type=checkbox id='chkInvoice' name='chkInvoice' " & IIf(blnIncludeInvoice, "", " disabled ") & " " & IIf(dtInvoiceDtl.Rows(intLoop).Item("InsertFlag") = 0, "", " checked ") & " value='" & Trim(dtInvoiceDtl.Rows(intLoop).Item("pRowID")) & "' onclick='javascript:CalTotal()' />")
                Response.Write("<input id='hdInvoiceRowID' name='hdInvoiceRowID' type='hidden' value='" & Trim(dtInvoiceDtl.Rows(intLoop).Item("pRowID")) & "'>")
                Response.Write("&nbsp;</td>")

                ' Inv No.
                Response.Write("<td " & strTooltip & " align='left' nowrap valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & dtInvoiceDtl.Rows(intLoop).Item("pRowID") & Chr(34) & ")'>")
                Response.Write(Replace(Trim(dtInvoiceDtl.Rows(intLoop).Item("InvNo")), "'", "&#39;"))
                Response.Write("</a>&nbsp;</td>")

                ' Inv Date
                Response.Write("<td " & strTooltip & " width='1%' nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoiceDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(intLoop).Item("InvDt"), intDtFormat, True))
                Response.Write("</a>&nbsp;</td>")

                ' No. of Pcs
                Response.Write("<td " & strTooltip & " nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' name='txtNoOfPcs' id='txtNoOfPcs' value='" & Format(dtInvoiceDtl.Rows(intLoop).Item("NoOfPieces"), "0") & "' readOnly class='InputNoBorder questext2 XXSmall' style='width:100%;Text-Align:Right' />")
                Response.Write("</td>")

                ' Carton Series
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoiceDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")'>")
                Response.Write(Replace(Trim(dtInvoiceDtl.Rows(intLoop).Item("CartonSeries")), "'", "&#39;"))
                Response.Write("</a>&nbsp;</td>")

                ' No. of Carton
                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' name='txtNoOfCarton' id='txtNoOfCarton' value='" & Format(dtInvoiceDtl.Rows(intLoop).Item("TotalNoCarton"), "0") & "' readOnly class='InputNoBorder questext2 XXSmall' style='width:100%;Text-Align:Right' />")
                Response.Write("</td>")

                ' Loaded Cartons
                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' name='txtLoadedCarton' id='txtLoadedCarton' value='" & Format(dtInvoiceDtl.Rows(intLoop).Item("LoadedCartons"), "0") & "' readOnly class='InputNoBorder questext2 XXSmall' style='width:100%;Text-Align:Right' />")
                Response.Write("</td>")

                ' CBM
                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' name='txtCBM' id='txtCBM' value='" & Format(dtInvoiceDtl.Rows(intLoop).Item("TotalCBM"), "0.###") & "' readOnly class='InputNoBorder questext2 XXSmall' style='width:100%;Text-Align:Right' />")
                Response.Write("</td>")

                ' Gross Weight
                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' name='txtGrossWt' id='txtGrossWt' value='" & Format(dtInvoiceDtl.Rows(intLoop).Item("TotalGrossWt"), "0.###") & "' readOnly class='InputNoBorder questext2 XXSmall' style='width:100%;Text-Align:Right' />")
                Response.Write("</td>")

                ' Gross Weight
                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write(Trim(dtInvoiceDtl.Rows(intLoop).Item("Currency")) & " " & Format(dtInvoiceDtl.Rows(intLoop).Item("vInvoiceValue"), "##,##0.00"))
                Response.Write("</td>")

                ' FCR No.
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtFCRNo' name='txtFCRNo' maxlength='50' value='" & Replace(Trim(dtInvoiceDtl.Rows(intLoop).Item("FCRNo")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%;' />")
                Response.Write("</td>")

                ' FCR Date
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtFCRDate", "hdFCRDate", CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(intLoop).Item("FCRDate")), , intMode > 0, False, intLoop, , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
                Response.Write("</td>")

                ' SB No.
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtSBNo' name='txtSBNo' maxlength='50' value='" & Replace(Trim(dtInvoiceDtl.Rows(intLoop).Item("SBNo")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%;' />")
                Response.Write("</td>")

                ' SB Date
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtSBDate", "hdSBDate", CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(intLoop).Item("SBDate")), , intMode > 0, False, intLoop, , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
                Response.Write("</td>")

                ' SB Remarks
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtSBRemarks' name='txtSBRemarks' maxlength='250' value='" & Replace(Trim(dtInvoiceDtl.Rows(intLoop).Item("SBRemarks")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' />")
                Response.Write("</td>")

                ' EP Copy Receipt Date
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                If intSailedOut = 1 Then
                    Response.Write("<table cellspacing='0' cellpadding='0' border='0'><tr><td nowrap width='1%'>")
                    Response.Write("<input type='checkbox' name='chkEPCopy' id='chkEPCopy' value='1' " & IIf(IsDBNull(dtInvoiceDtl.Rows(intLoop).Item("EPCopyReceiptDate")), "", " checked ") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='CheckClickEPCopyDt(" & intLoop & ")' />")
                    Response.Write("</td><td nowrap width='99%'>")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtEPCopy", "hdEPCopy", CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(intLoop).Item("EPCopyReceiptDate")), , intMode > 0, False, intLoop, , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
                    Response.Write("</td></tr></table>")
                Else
                    Response.Write("Pending")
                End If
                Response.Write("</td>")

                ' GSP/Celarix Submission
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                If intSailedOut = 1 Then
                    Response.Write("<table cellspacing='0' cellpadding='0' border='0'><tr><td nowrap width='1%'>")
                    Response.Write("<input type='checkbox' name='chkGSPCelarix' id='chkGSPCelarix' value='1' " & IIf(IsDBNull(dtInvoiceDtl.Rows(intLoop).Item("GSPCelarixSubmissionDate")), "", " checked ") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='CheckClickGSPCelarixCopDt(" & intLoop & ")' />")
                    Response.Write("</td><td nowrap width='99%'>")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtGSPCelarixDt", "hdGSPCelarixDt", CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(intLoop).Item("GSPCelarixSubmissionDate")), , intMode > 0, False, intLoop, , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , ))
                    Response.Write("</td></tr></table>")
                Else
                    Response.Write("Pending")
                End If
                Response.Write("</td>")

                ' Ship Via
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop " & IIf(Trim(dtInvoiceDtl.Rows(intLoop).Item("ShipViaID")) = Trim(dtHdr.Rows(0).Item("ShipViaID")), "questext2", "ErrorMessage") & "  XXSmall'>")
                Response.Write(Replace(Trim(dtInvoiceDtl.Rows(intLoop).Item("ShipViaDescr")), "'", "&#39;"))
                Response.Write("&nbsp;</td>")

                ' Port of Loading
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop " & IIf(Trim(dtInvoiceDtl.Rows(intLoop).Item("PortofLoadingID")) = Trim(dtHdr.Rows(0).Item("PortLoadingID")), "questext2", "ErrorMessage") & "  XXSmall'>")
                Response.Write(Replace(Trim(dtInvoiceDtl.Rows(intLoop).Item("PortofLoadingDescr")), "'", "&#39;"))
                Response.Write("&nbsp;</td>")

                ' Port of Discharge
                Response.Write("<td align='left' valign='top' class='BorderRightSilver BorderTop " & IIf(Trim(dtInvoiceDtl.Rows(intLoop).Item("PortofDischargeID")) = Trim(dtHdr.Rows(0).Item("PortDischargeID")), "questext2", "ErrorMessage") & " XXSmall'>")
                Response.Write(Replace(Trim(dtInvoiceDtl.Rows(intLoop).Item("PortofDischargeDescr")), "'", "&#39;"))
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
            Next
            ' =========================================================================================================

            ' -- Put Summary ---------------------------------------------------
            Response.Write("<tr class='yellow'>")

            ' Inv No.
            Response.Write("<td colspan='2' nowrap align='right' valign='top' class='BorderLeftSilver BorderRight BorderTop'>")
            Response.Write("<input type='text' name='txtSumInvoice' id='txtSumInvoice' value='" & Format(dblL0Invoices, "0") & "' readOnly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;Text-Align:Right' />")
            Response.Write("</td>")
            ' Inv Date
            Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop'>&nbsp;</td>")

            ' No. of Pcs
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop'>")
            Response.Write("<input type='text' name='txtSumNoOfPcs' id='txtSumNoOfPcs' value='" & Format(dblL0NoOfPieces, "0") & "' readOnly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;Text-Align:Right' />")
            Response.Write("</td>")

            ' Carton Series
            Response.Write("<td align='left' valign='top' class='BorderRight BorderTop'>&nbsp;</td>")

            ' No. of Carton
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop'>")
            Response.Write("<input type='text' name='txtSumNoOfCarton' id='txtSumNoOfCarton' value='" & Format(dblL0TotalNoCarton, "0") & "' readOnly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;Text-Align:Right' />")
            Response.Write("</td>")

            ' Loaded Cartons
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop'>")
            Response.Write("<input type='text' name='txtSumLoadedCarton' id='txtSumLoadedCarton' value='" & Format(dblL0LoadedCartons, "0") & "' readOnly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;Text-Align:Right' />")
            Response.Write("</td>")

            ' CBM
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop'>")
            Response.Write("<input type='text' name='txtSumCBM' id='txtSumCBM' value='" & Format(dblL0TotalCBM, "0.###") & "' readOnly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;Text-Align:Right' />")
            Response.Write("</td>")

            ' Gross Weight
            Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop'>")
            Response.Write("<input type='text' name='txtSumGrossWt' id='txtSumGrossWt' value='" & Format(dblL0TotalGrossWt, "0.###") & "' readOnly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;Text-Align:Right' />")
            Response.Write("</td>")

            ' SB No.
            Response.Write("<td colspan='12' align='left' valign='top' class='BorderRightSilver BorderTop'>&nbsp;</td>")

            Response.Write("</tr>")
            ' -- End - Summary -------------------------------------------------
            Response.Write("<tr><td colspan='21' class='NinePX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim Qry As String
            Dim blnHdrDirty, blnInvoiceDirty As Boolean
            Dim dsVal As DataSet

            ' -- Get Form Values to Datatables ------------------------
            blnHdrDirty = GetHeaderDetails()
            If Trim(strpRowID) <> "" Then
                blnInvoiceDirty = GetInvoiceDetails()
            End If
            '----------------------------------------------------------

            '-- Server side Validations -------------------------------
            Qry = " Select * from VesselAWBDtl " & _
                " Where AWBNo = '" & Replace(Trim(dtHdr.Rows(0).Item("AWBNo")), "'", "''") & "' " & _
                "       And HAWBNo = '" & Replace(Trim(dtHdr.Rows(0).Item("HAWBNo")), "'", "''") & "' " & _
                "       And VesselHdrID = '" & Trim(strVesselHdrID) & "' " & _
                "       And pRowID <> '" & strpRowID & "' "
            dsVal = CommonFxn.GetData(Qry)

            If dsVal.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg(IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "Airway Bill", "Bill of Lading") & " already exists!")
                Exit Sub
            End If
            ' ----------------------------------------------------------

            ' -- Begin Trans -------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            '-- Save Header Information --------------------------------
            If blnHdrDirty Then
                If strpRowID = "" Then
                    strpRowID = CommonFxn.GenerateNewID("VesselAWBDtl")
                    Qry = "Insert into VesselAWBDtl ( pRowID, LocID, VesselHdrID, " & _
                        " AWBNo, AWBDate, HAWBNo, CustomerID, VendorID, " & _
                        " AWBCarton, AWBVolume, AWBGrossWt, " & _
                        " recEnable, recDirty, recAddUser, recUser ) " & _
                        " Values ( '" & Trim(strpRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(strVesselHdrID) & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("AWBNo")), "'", "''") & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AWBDate"), intDtFormat), intDtFormat) & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("HAWBNo")), "'", "''") & "', " & _
                        " '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "', " & _
                        " '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "', " & _
                        " " & dtHdr.Rows(0).Item("AWBCarton") & ", " & _
                        " " & dtHdr.Rows(0).Item("AWBVolume") & ", " & _
                        " " & dtHdr.Rows(0).Item("AWBGrossWt") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(Qry, strpRowID, "Insertion", "VesselAWBDtl") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert the header record!")
                        Exit Sub
                    End If

                    If Trim(strpRowID) <> "" And Trim(strInvoiceHdrID) <> "" Then
                        Qry = " Update InvoiceHdr Set " & _
                            " AWBNo = '" & Trim(strpRowID) & "' " & _
                            " Where pRowID = '" & Trim(strInvoiceHdrID) & "'"

                        If CommonFxn.ExecuteQuery(Qry, Trim(strInvoiceHdrID), "Updation of Header ", "InvoiceHdr") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not update the Invoice record!")
                            Exit Sub
                        End If

                    End If
                Else
                    Qry = " Update VesselAWBDtl set " & _
                        " AWBNo = '" & Replace(Trim(dtHdr.Rows(0).Item("AWBNo")), "'", "''") & "', " & _
                        " AWBDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AWBDate"), intDtFormat), intDtFormat) & ", " & _
                        " HAWBNo = '" & Replace(Trim(dtHdr.Rows(0).Item("HAWBNo")), "'", "''") & "', " & _
                        " CustomerID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "', " & _
                        " VendorID = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "', " & _
                        " AWBCarton = " & dtHdr.Rows(0).Item("AWBCarton") & ", " & _
                        " AWBVolume = " & dtHdr.Rows(0).Item("AWBVolume") & ", " & _
                        " AWBGrossWt = " & dtHdr.Rows(0).Item("AWBGrossWt") & ", " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(Qry, strpRowID, "Updation of Header ", "VesselAWBDtl") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update the header record!")
                        Exit Sub
                    End If
                End If
            End If
            '-- End Header --------------------------------------------

            '-- Save Invoice Detail Information -----------------------
            If blnInvoiceDirty Then
                If Not SaveInvoiceDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            '-- End Invoice Detail ------------------------------------
            POFxn.UpdateShipValue(strpRowID, 2)

            CommonFxn.ExecuteQuery("Commit Tran")
            If Trim(strpRowID) <> "" And Trim(strInvoiceHdrID) <> "" Then
                Response.Redirect("" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/InvoiceEntry.aspx?OptionID=301031000&mode=2&pRowID=" & Trim(strInvoiceHdrID) & "&Param=", True)
            End If

            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Get Data "
        Private Function GetHeaderDetails() As Boolean
            Dim blnDirty As Boolean

            ' -- Get Header Information ----------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AWBNo", Trim(Request("txtAWBNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AWBDate", Trim(Request("txtAWBDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "HAWBNo", Trim(Request("txtHouseAWB")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustomerID", Trim(Request("hdCustomerID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Trim(Request("hdVendorID")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AWBCarton", Val(Request("txtSumNoOfCarton")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AWBVolume", Val(Request("txtSumCBM")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AWBGrossWt", Val(Request("txtSumGrossWt")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DocDspID", Trim(Request("txtCCode")), blnDirty)

            Return blnDirty
            ' --------------------------------------------------------------------
        End Function

#End Region

#Region " Get & Save Invoice Details "
        Private Function SaveInvoiceDetails() As Boolean
            Dim i As Integer
            Dim strQry As String

            For i = 0 To dtInvoiceDtl.Rows.Count - 1
                If Trim(dtInvoiceDtl.Rows(i).Item("InsertFlag")) = 1 Then
                    strQry = "Update InvoiceHdr set AWBNo='" & Trim(dtHdr.Rows(0).Item("pRowID")) & "', " & _
                        " SBRemarks =  '" & Replace(Trim(dtInvoiceDtl.Rows(i).Item("SBRemarks")), "'", "''") & "', " & _
                        " SBNo =  '" & Replace(Trim(dtInvoiceDtl.Rows(i).Item("SBNo")), "'", "''") & "', " & _
                        " SBDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(i).Item("SBDate"), intDtFormat), intDtFormat) & ", " & _
                        " FCRNo =  '" & Replace(Trim(dtInvoiceDtl.Rows(i).Item("FCRNo")), "'", "''") & "', " & _
                        " FCRDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(i).Item("FCRDate"), intDtFormat), intDtFormat) & ", " & _
                        " EPCopyReceiptDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(i).Item("EPCopyReceiptDate"), intDtFormat), intDtFormat) & ", " & _
                        " GSPCelarixSubmissionDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtInvoiceDtl.Rows(i).Item("GSPCelarixSubmissionDate"), intDtFormat), intDtFormat) & ", " & _
                        " recDirty=1, recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & dtInvoiceDtl.Rows(i).Item("pRowID") & "' "
                    If CommonFxn.ExecuteQuery(strQry, dtInvoiceDtl.Rows(i).Item("pRowID"), "Updation", "VesselPOItemDtl") < 0 Then
                        ErrorCode2Msg("Could not Update the Detail record(s)!")
                        Return False
                    End If
                Else
                    strQry = "Update InvoiceHdr set AWBNo =  Null, " & _
                        " SBNo = '', SBDate = Null, SBRemarks =  '', " & _
                        " EPCopyReceiptDate = Null, GSPCelarixSubmissionDate = Null, " & _
                        " recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & dtInvoiceDtl.Rows(i).Item("pRowID") & "' And AWBNo IS NOT NULL "
                    If CommonFxn.ExecuteQuery(strQry, dtInvoiceDtl.Rows(i).Item("pRowID"), "Updation", "VesselPOItemDtl") < 0 Then
                        ErrorCode2Msg("Could not Update the Detail record(s)!")
                        Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetInvoiceDetails() As Boolean
            Dim drDetail() As DataRow
            Dim arr(), arrRow(), strSBDate, strEPCopyDate As String
            Dim intCounter As Integer
            Dim blnDetailDirty As Boolean = False

            If Trim(Request("hdInvoiceDtl")) = "" Then Return False
            arrRow = Split(Request("hdInvoiceDtl"), "|~!")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 9 Then ReDim Preserve arr(8)
                drDetail = dtInvoiceDtl.Select("pRowID='" & Trim(arr(0)) & "' ")

                If drDetail.Length > 0 Then
                    strSBDate = CommonFxn.DateCheck.GetNearestDate(arr(2), 0)
                    strEPCopyDate = CommonFxn.DateCheck.GetNearestDate(arr(4), 0)

                    If drDetail(0).Item("SBNo") <> Trim(arr(1)) _
                            Or drDetail(0).Item("SBRemarks") <> Trim(arr(3)) _
                            Or drDetail(0).Item("InsertFlag") <> Val(arr(5)) Then
                        drDetail(0).Item("SBNo") = Trim(arr(1))
                        drDetail(0).Item("SBRemarks") = Trim(arr(3))
                        drDetail(0).Item("InsertFlag") = Val(arr(5))
                        blnDetailDirty = True
                    End If

                    blnDetailDirty = FrontObject.SetValueToDataRow(drDetail(0), "SBDate", arr(2), blnDetailDirty, "D")
                    blnDetailDirty = FrontObject.SetValueToDataRow(drDetail(0), "EPCopyReceiptDate", arr(4), blnDetailDirty, "D")
                    blnDetailDirty = FrontObject.SetValueToDataRow(drDetail(0), "GSPCelarixSubmissionDate", arr(6), blnDetailDirty, "D")

                    blnDetailDirty = FrontObject.SetValueToDataRow(drDetail(0), "FCRNo", arr(7), blnDetailDirty)
                    blnDetailDirty = FrontObject.SetValueToDataRow(drDetail(0), "FCRDate", arr(8), blnDetailDirty, "D")
                End If
            Next
            Return blnDetailDirty
        End Function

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
            sbScript.Append(" InitJS('VESSELAWBENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

    End Class

End Namespace
