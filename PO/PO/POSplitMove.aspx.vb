Namespace BuyerEaseBH

    Partial Class POSplitMove
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtSrcPO, dtSrcPOSizes, dtSrcPOShipTo, dtSrcPOShipToSizes, dtTgtPO As New DataTable

        Public strOptionID, strPOSetRowID, strPOTypeID, strPOTypeDescr, strTargetPOID, strContextString, strCommentString, strCaptionConfigPrefix As String
        Public strNewPOID, strNewSetRowID, strSzID, strFld As String
        Public intDtFormat, intParentID, intCloseMe, intSzCol As Integer
        Public blnShowCompany, blnShowCustomer, blnShowVendor As Boolean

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

#Region " Load Data "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(POSplitMove))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strPOSetRowID = Trim(Request("POSetRowID"))
            strTargetPOID = Trim(Request("TargetPOID"))
            intParentID = Val(Request("ParentID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg("")
            Me.Title = strContextString
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function

        Private Function LoadData() As Boolean
            Dim strSql As String
            ' ------ Load Source PO Details -----------------------------------------
            strSql = " Select POHdr.pRowID As POID, POHdr.POType, " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.IIPONo, POHdr.ReciptDate, " & _
                " POHdr.OrderType, POHdr.Status, POItemHdr.Status As POItemStatus, POItemHdr.HotStatus, POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                " POHdr.VendorID, vend.DisplayName As VendorName, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') as CompanyName, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(POHdr.QRID,'') As QRID, " & _
                " ISNULL(POHdr.LRID,'') As LRID, ISNULL(POHdr.QPAID,'') As QPAID, " & _
                " POItemHdr.pRowID As ItemHdrRowID, ISNULL(POItemHdr.ItemID,'') As SetItemID, " & _
                " POItemHdr.Qty As OrderQty, POItemHdr.Qty As SrcQty, Convert(money,0) As TgtQty, POItemHdr.QCQty, " & _
                " ISNULL(POItemHdr.ItemSet,'') As ItemSet, ISNULL(itmSet.ItemNo,'') As ItemNo, " & _
                " ISNULL(POItemHdr.ColorID,'') As ColorID, ISNULL(gdHdrClr.MainDescr,'') As SetColorDescr, " & _
                " ISNULL(POItemHdr.SizeGroupID,'') As SizeGroupID, " & _
                " POItemHdr.CustomerItemRef, POItemHdr.CustomerItemRef2, POItemHdr.VendorItemRef,POItemHdr.BarCodeCaption+' '+ POItemHdr.UPCNo as UPCNo, " & _
                " POItemHdr.CustomerItemDescr, POItemHdr.HotStatus, " & _
                " " & _
                " ISNULL(POItemHdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID, " & _
                " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate, " & _
                " " & _
                " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode " & _
                " From POItemHdr " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " Left Join ItemMst itmSet on itmSet.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = POItemHdr.SOItemDtlID " & _
                " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                " Where POItemHdr.pRowID = '" & strPOSetRowID & "' "
            If CommonFxn.User.ContactType > 0 Then strSql &= " And 1=2 "
            strSql &= " And " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " > 0 "
            ' ------ Load Source PO Size Details ------------------------------------
            strSql &= "              " & Chr(253) & "            " & _
                " Select POSz.SizeID, gdSz.SizeGroupDescr, POSz.OrderQty, POSz.OrderQty As SrcQty, Convert(money,0) As TgtQty, " & _
                " ISNULL(POSz.Price,0) As Price, ISNULL(POSz.PurPrice,0) As PurPrice " & _
                " From POItemHdrSizeDtl POSz " & _
                " Inner Join GenSizeGroupMst gdSz on gdSz.pRowID = POSz.SizeID " & _
                " where POSz.POItemHdrID = '" & strPOSetRowID & "' " & _
                " Order by gdSz.SeqNo "
            ' -----------------------------------------------------------------------
            ' ------ Load Source PO Ship To wise Quantity Break-up ------------------
            strSql &= "              " & Chr(253) & "            " & _
                " Select POShip2.ShipToID, gdShip2.DisplayName As ShipToName, POShip2.OrderQty, POShip2.OrderQty As SrcQty, Convert(money,0) As TgtQty " & _
                " From POItemHdrShipToDtl POShip2 " & _
                " Inner Join AssoAddress gdShip2 on gdShip2.pRowID = POShip2.ShipToID " & _
                " where POShip2.POItemHdrID = '" & strPOSetRowID & "' " & _
                " Order by POShip2.ShipToID, gdShip2.DisplayName "
            ' -----------------------------------------------------------------------
            ' ------ Load Source PO Ship To wise Size wise Quantity Break-up --------
            strSql &= "              " & Chr(253) & "            " & _
                " Select POSz.ShipToID, POSz.SizeID, POSz.OrderQty, POSz.OrderQty As SrcQty, Convert(money,0) As TgtQty " & _
                " From POItemHdrShipToSizeDtl POSz " & _
                " where POSz.POItemHdrID = '" & strPOSetRowID & "' " & _
                " Order by POSz.ShipToID, POSz.SizeID "
            ' -----------------------------------------------------------------------

            If Trim(strTargetPOID) <> "" And Trim(strTargetPOID) <> "NEWPO" Then
                ' ------ Load Target PO Details -----------------------------------------
                strSql &= "              " & Chr(253) & "            " & _
                    " Select POHdr.pRowID As POID, POHdr.POType,  " & _
                    " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                    " POHdr.BuyerPODt, POHdr.IIPONo, POHdr.ReciptDate, " & _
                    " POHdr.OrderType, POHdr.Status, POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                    " POHdr.VendorID, vend.DisplayName As VendorName, " & _
                    " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(POHdr.QRID,'') As QRID, " & _
                    " ISNULL(POHdr.LRID,'') As LRID, ISNULL(POHdr.QPAID,'') As QPAID, " & _
                    " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode " & _
                    " From POHdr " & _
                    " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                    " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                    " Where POHdr.pRowID = '" & strTargetPOID & "' "
                strSql &= " And " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " > 0 "
                ' -----------------------------------------------------------------------
            End If
            Dataset = CommonFxn.GetData(strSql)
            dtSrcPO = Dataset.Tables(0)
            dtSrcPOSizes = Dataset.Tables(1)
            dtSrcPOShipTo = Dataset.Tables(2)
            dtSrcPOShipToSizes = Dataset.Tables(3)
            If Dataset.Tables.Count > 4 Then dtTgtPO = Dataset.Tables(4)

            If dtSrcPO.Rows.Count < 1 Then Return False

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtSrcPO.Rows(0).Item("POType")
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            '------------------------------------------------------------------

            strContextString = IIf(Trim(strTargetPOID) = "", "Split", "Move") & " - " & strPOTypeDescr
            If Trim(dtSrcPO.Rows(0).Item("BuyerPONo")) <> "" And blnShowCustomer Then
                strContextString &= " No. " & Trim(dtSrcPO.Rows(0).Item("BuyerPONo"))
            Else
                strContextString &= " No. " & Trim(dtSrcPO.Rows(0).Item("IIPONo"))
            End If
            strContextString &= " / Item No. "
            If Trim(dtSrcPO.Rows(0).Item("SetItemID")) = "" Then
                strContextString &= Trim(dtSrcPO.Rows(0).Item("ItemSet"))
            Else
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strContextString &= Trim(dtSrcPO.Rows(0).Item("ItemNo"))
                Else
                    strContextString &= Trim(FrontObject.removeZeros(dtSrcPO.Rows(0).Item("ItemNo"), 2))
                End If
            End If
            If Trim(dtSrcPO.Rows(0).Item("SetColorDescr")) <> "" Then strContextString &= " (" & Trim(dtSrcPO.Rows(0).Item("SetColorDescr")) & ")"
            Return True
        End Function
#End Region

#Region " Displat Data "
        Public Sub DisplayData()
            Dim strPOIAnchor, strValue As String

            strPOIAnchor = "javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtSrcPO.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtSrcPO.Rows(0).Item("ItemHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtSrcPO.Rows(0).Item("POType")) > 50, "302016000", "301016000") & Chr(34) & ")"

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")

            If intParentID = 0 Then
                FrontObject.GetPageHeader("POSplitMove", False, False, 5, 1, strPOTypeDescr, "<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:Close() />&nbsp;")
                'Response.Write("<TR class='GroupHead' height='20'>")
                'Response.Write("<td colspan='5'>&nbsp;" & Trim(strContextString) & "&nbsp;</td>")
                'Response.Write("<td align='right'>")
                'Response.Write("<INPUT id='btnClose' class='InputTopButton' onclick='javascript:Close()' type='button' value='Exit' name='btnClose'>&nbsp;")
                'Response.Write("</td>")
                'Response.Write("</tr>")
            End If

            ' -- Customer, Buyer PO No. & Date --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Customer", "Company") & "&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
            If blnShowCustomer Then
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtSrcPO.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions'>" & dtSrcPO.Rows(0).Item("CustomerName") & "</a>")
            Else
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtSrcPO.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtSrcPO.Rows(0).Item("CompanyName") & "</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
            Response.Write("" & dtSrcPO.Rows(0).Item("BuyerPONo") & "")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtSrcPO.Rows(0).Item("BuyerPODt")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Vendor, PO No. & Receipt Date --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            If blnShowVendor Then
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtSrcPO.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions'>" & dtSrcPO.Rows(0).Item("VendorName") & "</a>")
            Else
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtSrcPO.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtSrcPO.Rows(0).Item("CompanyName") & "</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21"))) & "&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtSrcPO.Rows(0).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtSrcPO.Rows(0).Item("POType")) > 50, "302016000", "301016000") & Chr(34) & ")' class='questions Bold'>")
            Response.Write("" & Trim(dtSrcPO.Rows(0).Item("IIPONo")) & "</a>")
            If dtSrcPO.Rows(0).Item("OrderType") > 0 Then Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtSrcPO.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & IIf(dtSrcPO.Rows(0).Item("Status") > 0, " /", "") & "</sup></span>")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtSrcPO.Rows(0).Item("Status") = 65, "Closed", IIf(dtSrcPO.Rows(0).Item("Status") = 50, "Cancel", IIf(dtSrcPO.Rows(0).Item("Status") = 70, "Approved", IIf(dtSrcPO.Rows(0).Item("Status") = 20, "On Hold", "")))) & "</sup></span>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Receipt Date", "Issue Date") & "&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtSrcPO.Rows(0).Item("ReciptDate")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Set Description & Set Qty ------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Set Description&nbsp;</td>")
            Response.Write("<td width='78%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            If Trim(dtSrcPO.Rows(0).Item("SetItemID")) <> "" Then Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtSrcPO.Rows(0).Item("SetItemID") & Chr(34) & ")' class='AncHomePage'>")
            If Trim(dtSrcPO.Rows(0).Item("SetItemID")) = "" Then
                Response.Write(dtSrcPO.Rows(0).Item("ItemSet"))
            Else
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    Response.Write(Trim(dtSrcPO.Rows(0).Item("ItemNo")))
                Else
                    Response.Write(FrontObject.removeZeros(dtSrcPO.Rows(0).Item("ItemNo"), 2))
                End If
            End If
            If Trim(dtSrcPO.Rows(0).Item("SetColorDescr")) <> "" Then Response.Write(" (" & Trim(dtSrcPO.Rows(0).Item("SetColorDescr")) & ")")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtSrcPO.Rows(0).Item("POItemStatus") = 65, "Closed", IIf(dtSrcPO.Rows(0).Item("POItemStatus") = 50, "Cancel", IIf(dtSrcPO.Rows(0).Item("POItemStatus") = 20, "On Hold", ""))) & "</sup></span>")
            Response.Write("</a>&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Quantity&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='right' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("" & Format(dtSrcPO.Rows(0).Item("OrderQty"), "##,##0.##") & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Item Ref - Customer, Vendor, & UPC ---------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("<a href='" & strPOIAnchor & "' class='questext2'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")), Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32"))) & "</a>")
            Response.Write("&nbsp;<img style='CURSOR: pointer' alt='Set Item Visibility' " _
                & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtSrcPO.Rows(0).Item("HotStatus"))) & "' " _
                & " " & IIf(True, "onclick='TogglePOItemVisibility(this," & Chr(34) & Trim(dtSrcPO.Rows(0).Item("ItemHdrRowID")) & Chr(34) & ", " & Val(CommonFxn.GetValidationValue(10)) & ")' ", "") & " " _
                & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' " & IIf(InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1, "width='38%'", "width='68%' colspan='3'") & " class='BorderRight BorderBottom'>")
            Response.Write("<a href='" & strPOIAnchor & "' class='questext2'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, dtSrcPO.Rows(0).Item("VendorItemRef"), dtSrcPO.Rows(0).Item("CustomerItemRef")) & "</a>")
            Response.Write("&nbsp;</td>")

            If InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0 Then
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Customer Order Ref.&nbsp;</td>")
                Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")

                If Trim(dtSrcPO.Rows(0).Item("SOItemDtlID")) <> "" Then
                    Response.Write("<a href='" & strPOIAnchor & "' class='questext2'>")
                    Response.Write(IIf(Trim(dtSrcPO.Rows(0).Item("SOBuyerPONo")) <> "", Trim(dtSrcPO.Rows(0).Item("SOBuyerPONo")), Trim(FrontObject.removeZeros(dtSrcPO.Rows(0).Item("SOID"), 3))))
                    If Not IsDBNull(dtSrcPO.Rows(0).Item("SODeliveryDate")) Then
                        Response.Write(" Deliver by: " & CommonFxn.DateCheck.DateToString(dtSrcPO.Rows(0).Item("SODeliveryDate")))
                    ElseIf Not IsDBNull(dtSrcPO.Rows(0).Item("SOReciptDate")) Then
                        Response.Write(" Received on: " & CommonFxn.DateCheck.DateToString(dtSrcPO.Rows(0).Item("SOReciptDate")))
                    End If
                    Response.Write("</a>")
                End If
                Response.Write("&nbsp;</td>")
            ElseIf InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1 Then
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
                Response.Write("<a href='" & strPOIAnchor & "' class='questext2'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a href='" & strPOIAnchor & "' class='questext2'>" & dtSrcPO.Rows(0).Item("VendorItemRef") & "</a>")
                Response.Write("&nbsp;</td>")
            End If

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;BarCode&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<a href='" & strPOIAnchor & "' class='questext2'>" & dtSrcPO.Rows(0).Item("UPCNo") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Quantity Details ---------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='6' align='left' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderTopSilver questext2 SmallCaps Bold'>&nbsp;")
            If Trim(strTargetPOID) <> "" And dtTgtPO.Rows.Count > 0 Then
                Response.Write("Move to PO No.&nbsp;<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtTgtPO.Rows(0).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtTgtPO.Rows(0).Item("POType")) > 50, "302016000", "301016000") & Chr(34) & ")' class='questions'>" & IIf(Trim(dtTgtPO.Rows(0).Item("BuyerPONo")) = "", Trim(dtTgtPO.Rows(0).Item("IIPONo")), dtTgtPO.Rows(0).Item("BuyerPONo")) & "</a>")
                strValue = ""
                If dtTgtPO.Rows(0).Item("OrderType") > 0 Then
                    strValue = IIf(dtTgtPO.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & " "
                End If
                If dtTgtPO.Rows(0).Item("Status") > 0 Then
                    strValue &= IIf(dtTgtPO.Rows(0).Item("Status") = 65, "Close", IIf(dtTgtPO.Rows(0).Item("Status") = 50, "Cancel", IIf(dtTgtPO.Rows(0).Item("Status") = 70, "Approved", "On Hold"))) & " "
                End If
                If Trim(strValue) <> "" Then
                    Response.Write("<span class='ErrorMessage Bold'>&nbsp;<span class='ErrorMessage Bold'><sup>" & Trim(strValue) & "</sup></span>&nbsp;</span>")
                End If
            ElseIf Trim(strTargetPOID) <> "" Then : Response.Write("Move to New PO")
            Else : Response.Write("Split Quantites")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='6' align='center' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderBottomSilver'>")
            DisplayPOItemQtyDetail()
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------
            Response.Write("<tr height='26px' class='white'>")
            Response.Write("<td colspan='6' align=center valign=bottom>")
            Response.Write("<input type='button' name='btnSave' id='btnSave' value='Click here to " & IIf(Trim(strTargetPOID) = "", "Split", "Move") & "' onclick='callSubmit()' class='InputButtonBorder XXSmall' style='WIDTH: 160px; HEIGHT: 20px' TabIndex='50' />")
            Response.Write("</td></tr>")

            Response.Write("</table>")
        End Sub
        Public Sub DisplayPOItemQtyDetail()
            Dim intRow As Integer
            Dim dblValue, dblSrcValue, dblTgtValue As Double
            Dim blnSizeBreakup, blnShipToBreakup As Boolean
            Dim drSz() As DataRow

            ' --------- Initialize Variables --------------------------------------------------------
            blnSizeBreakup = dtSrcPOSizes.Rows.Count > 0
            blnShipToBreakup = dtSrcPOShipTo.Rows.Count > 0
            ' ---------------------------------------------------------------------------------------

            Response.Write("<table cellSpacing='0' cellPadding='0' width='40px' border='0'>")
            ' --------- Column Heading - Row 1 ------------------------------------------------------
            If blnSizeBreakup Then
                Response.Write("<tr class='silver'>")
                If blnShipToBreakup Then Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeftWhite BorderTopWhite questext2 Bold'>&nbsp;</td>")
                Response.Write("<td nowrap width='2%' colspan='2' align='center' valign='middle' class='BorderLeftWhite BorderTopWhite questext2 Bold'>&nbsp;Quantity&nbsp;</td>")
                For intSzCol = 0 To dtSrcPOSizes.Rows.Count - 1
                    strSzID = Trim(dtSrcPOSizes.Rows(intSzCol).Item("SizeID"))
                    Response.Write("<td nowrap width='2%' colspan='2' align='center' valign='middle' class='BorderLeftWhite BorderTopWhite questext2 Bold'>")
                    Response.Write("&nbsp;" & Trim(dtSrcPOSizes.Rows(intSzCol).Item("SizeGroupDescr")))
                    Response.Write("<input type='hidden' name='hdSetSizeID" & strSzID & "' id='hdSetSizeID" & strSzID & "' value='" & strSzID & "' />")
                    Response.Write("&nbsp;</td>")
                Next
                Response.Write("<td nowrap width='1%' class='BorderLeftWhite'>&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            ' --------- Column Heading - Row 2 ------------------------------------------------------
            Response.Write("<tr class='silver'>")
            If blnShipToBreakup Then Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeftWhite BorderTopWhite questext2 Bold'>&nbsp;Ship To&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftWhite BorderTopWhite questext2 Bold'>&nbsp;Leave&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftWhite BorderTopWhite questext2 Bold'>&nbsp;" & IIf(Trim(strTargetPOID) = "", "Split", "Move") & "&nbsp;</td>")
            If blnSizeBreakup Then
                For intSzCol = 0 To dtSrcPOSizes.Rows.Count - 1
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftWhite BorderTopWhite questext2'>&nbsp;Leave&nbsp;</td>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftWhite BorderTopWhite questext2'>&nbsp;" & IIf(Trim(strTargetPOID) = "", "Split", "Move") & "&nbsp;</td>")
                Next
            End If
            Response.Write("<td nowrap width='1%' class='BorderLeftWhite'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Ship To Rows ----------------------------------------------------------------
            If blnShipToBreakup Then
                For intRow = 0 To dtSrcPOShipTo.Rows.Count - 1
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='10%' valign='middle' class='BorderLeftWhite BorderTopWhite questext2'>")
                    Response.Write("<input type='hidden' name='hdQtyShipToID' id='hdQtyShipToID' value='" & Trim(dtSrcPOShipTo.Rows(intRow).Item("ShipToID")) & "' />")
                    Response.Write("&nbsp;" & Trim(dtSrcPOShipTo.Rows(intRow).Item("ShipToName")) & "&nbsp;</td>")

                    Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeftWhite BorderTopWhite questext2'>")
                    Response.Write("<input type='hidden' name='txtShipToOrderQty' id='txtShipToOrderQty' " _
                        & " value='" & Format(dtSrcPOShipTo.Rows(intRow).Item("OrderQty"), "##0.##") & "' />")
                    Response.Write("<input type='text' name='txtSrcShipToOrderQty' id='txtSrcShipToOrderQty' " _
                        & " value='" & Format(dtSrcPOShipTo.Rows(intRow).Item("SrcQty"), "##0.##") & "' " _
                        & " readOnly class='InputNoBorder questext2" & IIf(blnSizeBreakup, " Bold", "") & "' " _
                        & " style='width:60px;text-align:right; background-color: transparent; margin-left: 1px; margin-right: 1px' TabIndex='100' />")
                    Response.Write("</td>")

                    Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeftWhite BorderTopWhite questext2'>")
                    Response.Write("<input type='text' name='txtTgtShipToOrderQty' id='txtTgtShipToOrderQty' " _
                        & " value='" & Format(dtSrcPOShipTo.Rows(intRow).Item("TgtQty"), "##0.##") & "' " _
                        & " " & IIf(Not blnSizeBreakup, " onchange='checkTgtShipToOrderQty(" & intRow & ")' ", " readOnly ") & " " _
                        & " class='InputNoBorder questext2" & IIf(blnSizeBreakup, " Bold", "") & "' " _
                        & " style='width:60px;text-align:right; background-color: " & IIf(blnSizeBreakup, " transparent", "white") & "; margin-left: 1px; margin-right: 1px' />")
                    Response.Write("</td>")

                    If blnSizeBreakup Then
                        For intSzCol = 0 To dtSrcPOSizes.Rows.Count - 1
                            dblValue = 0 : dblSrcValue = 0 : dblTgtValue = 0
                            strSzID = Trim(dtSrcPOSizes.Rows(intSzCol).Item("SizeID"))
                            drSz = dtSrcPOShipToSizes.Select("ShipToID = '" & Trim(dtSrcPOShipTo.Rows(intRow).Item("ShipToID")) & "' " _
                                & " And SizeID = '" & Trim(dtSrcPOSizes.Rows(intSzCol).Item("SizeID")) & "'")
                            If drSz.Length > 0 Then
                                dblValue = drSz(0).Item("OrderQty")
                                dblSrcValue = drSz(0).Item("SrcQty")
                                dblTgtValue = drSz(0).Item("TgtQty")
                            End If

                            Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeftWhite BorderTopWhite questext2'>")
                            Response.Write("<input type='hidden' name='txtShipToOrderQty" & strSzID & "' id='txtShipToOrderQty" & strSzID & "' " _
                                & " value='" & Format(dblValue, "##0.##") & "' />")
                            Response.Write("<input type='text' name='txtSrcShipToOrderQty" & strSzID & "' id='txtSrcShipToOrderQty" & strSzID & "' " _
                                & " value='" & Format(dblSrcValue, "##0.##") & "' readOnly " _
                                & " class='InputNoBorder questext2' style='width:40px;text-align:right;background-color: transparent; margin-left: 1px; margin-right: 1px' TabIndex='100' />")
                            Response.Write("</td>")

                            Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeftWhite BorderTopWhite questext2'>")
                            Response.Write("<input type='text' name='txtTgtShipToOrderQty" & strSzID & "' id='txtTgtShipToOrderQty" & strSzID & "' " _
                                & " value='" & Format(dblTgtValue, "##0.##") & "' " _
                                & " onchange='checkTgtShipToSizeOrderQty(" & intRow & ", " & Chr(34) & strSzID & Chr(34) & ")' " _
                                & " class='InputNoBorder questext2' style='width:40px;text-align:right; background-color: white; margin-left: 1px; margin-right: 1px' />")
                            Response.Write("</td>")
                        Next
                    End If
                    Response.Write("<td nowrap width='1%' class='BorderLeftWhite'>&nbsp;</td>")
                    Response.Write("</tr>")
                Next
            End If
            ' ---------------------------------------------------------------------------------------

            ' --------- Order Qty -------------------------------------------------------------------
            Response.Write("<tr>")
            If blnShipToBreakup Then Response.Write("<td nowrap width='10%' align='right' valign='middle' class='BorderLeftWhite BorderTopWhite questext2 Bold'>&nbsp;Total&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeftWhite BorderTopWhite questext2'>")
            Response.Write("<input type='hidden' name='txtOrderQty' id='txtOrderQty' " _
                & " value='" & Format(dtSrcPO.Rows(0).Item("OrderQty"), "##0.##") & "' />")
            Response.Write("<input type='text' name='txtSrcOrderQty' id='txtSrcOrderQty' " _
                & " value='" & Format(dtSrcPO.Rows(0).Item("SrcQty"), "##0.##") & "' " _
                & " readOnly class='InputNoBorder questext2" & IIf(blnSizeBreakup Or blnShipToBreakup, " Bold", "") & "' " _
                & " style='width:60px;text-align:right; background-color: transparent; margin-left: 1px; margin-right: 1px' TabIndex='100' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeftWhite BorderTopWhite questext2'>")
            Response.Write("<input type='text' name='txtTgtOrderQty' id='txtTgtOrderQty' " _
                & " value='" & Format(dtSrcPO.Rows(0).Item("TgtQty"), "##0.##") & "' " _
                & " " & IIf(Not blnSizeBreakup And Not blnShipToBreakup, " onchange='checkTgtOrderQty()' ", " readOnly ") & " " _
                & " class='InputNoBorder questext2" & IIf(blnSizeBreakup Or blnShipToBreakup, " Bold", "") & "' " _
                & " style='width:60px;text-align:right; background-color: " & IIf(blnSizeBreakup Or blnShipToBreakup, " transparent", "white") & "; margin-left: 1px; margin-right: 1px' />")
            Response.Write("</td>")
            If blnSizeBreakup Then
                For intSzCol = 0 To dtSrcPOSizes.Rows.Count - 1
                    strSzID = Trim(dtSrcPOSizes.Rows(intSzCol).Item("SizeID"))
                    Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeftWhite BorderTopWhite questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                    Response.Write("<input type='hidden' name='txtOrderQty" & strSzID & "' id='txtOrderQty" & strSzID & "' " _
                        & " value='" & Format(dtSrcPOSizes.Rows(intSzCol).Item("OrderQty"), "##0.##") & "' />")
                    Response.Write("<input type='text' name='txtSrcOrderQty" & strSzID & "' id='txtSrcOrderQty" & strSzID & "' " _
                        & " value='" & Format(dtSrcPOSizes.Rows(intSzCol).Item("SrcQty"), "##0.##") & "' " _
                        & " readOnly class='InputNoBorder questext2 " & IIf(blnShipToBreakup, " Bold", "") & "' " _
                        & " style='width:40px;text-align:right; background-color: transparent; margin-left: 1px; margin-right: 1px' TabIndex='100' />")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeftWhite BorderTopWhite questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                    Response.Write("<input type='text' name='txtTgtOrderQty" & strSzID & "' id='txtTgtOrderQty" & strSzID & "' " _
                        & " value='" & Format(dtSrcPOSizes.Rows(intSzCol).Item("TgtQty"), "##0.##") & "' " _
                        & " " & IIf(Not blnShipToBreakup, " onchange='checkTgtSizeOrderQty(" & Chr(34) & strSzID & Chr(34) & ")' ", " readOnly ") & " " _
                        & " class='InputNoBorder questext2 " & IIf(blnShipToBreakup, " Bold", "") & "' " _
                        & " style='width:40px;text-align:right; background-color: " & IIf(blnShipToBreakup, " transparent", "white") & "; margin-left: 1px; margin-right: 1px' />")
                    Response.Write("</td>")
                Next
            End If
            Response.Write("<td nowrap width='1%' class='BorderLeftWhite'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------
            Response.Write("<tr><td colspan='" & ((dtSrcPOSizes.Rows.Count + 1) * 2) + IIf(blnShipToBreakup, 1, 0) & "' class='BorderTopWhite FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Split PO Set "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim intLoop As Integer
            Dim strQry, strOldPONo, strNewPONo As String

            ' --- Get Values -------------------------------------------------------------------
            GetPOItemWiseQty()
            GetPOItemSizeWiseQty()
            GetPOItemShipToWiseQty()
            GetPOItemShipToWiseSizeWiseQty()
            ' ----------------------------------------------------------------------------------

            strOldPONo = "" : strNewPONo = ""
            ' --- Build Comment String ---------------------------------------------------------
            ' Item & Units
            strCommentString = IIf(Trim(strTargetPOID) = "", "Spliting", "Moving") & " Item No. "
            If Trim(dtSrcPO.Rows(0).Item("SetItemID")) = "" Then
                strCommentString &= Trim(dtSrcPO.Rows(0).Item("ItemSet"))
            Else
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strCommentString &= Trim(dtSrcPO.Rows(0).Item("ItemNo"))
                Else
                    strCommentString &= Trim(FrontObject.removeZeros(dtSrcPO.Rows(0).Item("ItemNo"), 2))
                End If
            End If
            If Trim(dtSrcPO.Rows(0).Item("SetColorDescr")) <> "" Then strCommentString &= " (" & Trim(dtSrcPO.Rows(0).Item("SetColorDescr")) & ")"
            strCommentString &= ", quantity " & Format(dtSrcPO.Rows(0).Item("TgtQty"), "##,##0.##") & IIf(dtSrcPO.Rows(0).Item("SrcQty") > 0, " of " & Format(dtSrcPO.Rows(0).Item("SrcQty") + dtSrcPO.Rows(0).Item("TgtQty"), "##,##0.##"), "") & " unit(s) "

            If Trim(strTargetPOID) <> "" Then
                ' From PO
                If Trim(dtSrcPO.Rows(0).Item("BuyerPONo")) = "" Then
                    strOldPONo = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " " & Trim(dtSrcPO.Rows(0).Item("IIPONo"))
                Else
                    strOldPONo = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. " & Trim(dtSrcPO.Rows(0).Item("BuyerPONo"))
                End If
                strCommentString &= " from " & strOldPONo

                ' To PO
                If dtTgtPO.Rows.Count < 1 Then
                    strNewPONo = "New PO No. ##NEWPO## "
                Else
                    If Trim(dtSrcPO.Rows(0).Item("BuyerPONo")) = "" Then
                        strNewPONo = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " " & Trim(dtTgtPO.Rows(0).Item("IIPONo"))
                    Else
                        strNewPONo = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. " & Trim(dtTgtPO.Rows(0).Item("BuyerPONo"))
                    End If
                End If
                strCommentString &= " to " & strNewPONo
            End If
            ' ----------------------------------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' --- If Move to a NEW PO, Create the PO -------------------------------------------
            If Trim(strTargetPOID) = "NEWPO" Then
                strTargetPOID = CreateNewPO(dtSrcPO.Rows(0).Item("POID"))
                If Trim(strTargetPOID) = "" Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    strTargetPOID = "NEWPO"
                    ErrorCode2Msg("Could not Create a New Purchase Order!!")
                    Exit Sub
                End If
                strCommentString = Replace(strCommentString, "##NEWPO##", FrontObject.removeZeros(strTargetPOID, 3))
                strNewPONo = Replace(strNewPONo, "##NEWPO##", FrontObject.removeZeros(strTargetPOID, 3))
            End If
            ' ----------------------------------------------------------------------------------

            ' --- Insert Comments in PO(s) -----------------------------------------------------
            POFxn.InsertComment("51", dtSrcPO.Rows(0).Item("POID"), strCommentString)
            If Trim(strTargetPOID) <> "" Then POFxn.InsertComment("51", strTargetPOID, strCommentString)
            ' ----------------------------------------------------------------------------------

            ' --- Update Modification Log ------------------------------------------------------
            If Trim(strTargetPOID) <> "" Then   ' Move
                POFxn.InsertModLog("042", strPOSetRowID, "POItemHdr", "Style is moved from " & strOldPONo & " to " & strNewPONo & "")
            Else                                ' Split
                POFxn.InsertModLog("043", strPOSetRowID, "POItemHdr", Format(dtSrcPO.Rows(0).Item("TgtQty"), "##,##0.##") & " of " & Format(dtSrcPO.Rows(0).Item("SrcQty") + dtSrcPO.Rows(0).Item("TgtQty"), "##,##0.##") & " unit(s) are splitted")
            End If
            ' ----------------------------------------------------------------------------------

            ' --- If Move Full, Update PO ID in POItemHdr --------------------------------------
            If Trim(strTargetPOID) <> "" And dtSrcPO.Rows(0).Item("SrcQty") <= 0 Then       ' If Move Full
                strQry = "Update POItemHdr Set POID = '" & Trim(strTargetPOID) & "' " & _
                    " Where pRowID = '" & strPOSetRowID & "' "
                If CommonFxn.ExecuteQuery(strQry, strPOSetRowID, "Move Set (Full)", "POItemHdr") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not move the item to another PO")
                    Exit Sub
                End If
                CommonFxn.ExecuteQuery("Commit Tran")
                ErrorCode2Msg("")
                intCloseMe = 2

                ' Insert Comments in PO Set(s)
                POFxn.InsertComment("52", strPOSetRowID, strCommentString)
                Exit Sub
            End If
            ' ----------------------------------------------------------------------------------

            ' --- If Split Or Move Part, Update Set Qty in Source ------------------------------
            If Not UpdateSetRecords() Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' ----------------------------------------------------------------------------------

            ' --- If Split Or Move Part, Insert Target Records ---------------------------------
            If Not InsertSetRecords() Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' ----------------------------------------------------------------------------------

            ' --- If Split Or Move Part, Insert Deliver Ext.Records ---------------------------------
            If Not InsertDeliverExt(strPOSetRowID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' ----------------------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            strNewPOID = IIf(Trim(strTargetPOID) <> "", strTargetPOID, dtSrcPO.Rows(0).Item("POID"))
            ErrorCode2Msg("")
            intCloseMe = 1
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#End Region

#Region " Get Data "
        Private Sub GetPOItemWiseQty()
            dtSrcPO.Rows(0).Item("SrcQty") = Val(Request("txtSrcOrderQty"))
            dtSrcPO.Rows(0).Item("TgtQty") = Val(Request("txtTgtOrderQty"))
        End Sub
        Private Sub GetPOItemSizeWiseQty()
            Dim i As Integer
            Dim strTemp, arrRow(), arr() As String
            Dim dRow() As DataRow

            strTemp = Trim(Request("hdSaveSizeWiseQty"))
            If Trim(strTemp) = "" Then Exit Sub
            arrRow = Split(strTemp, "|~!")
            If IsNothing(arrRow) Then Exit Sub

            For i = 0 To arrRow.Length - 1
                arr = Split(arrRow(i), "!~|")
                If arr.Length < 3 Then ReDim Preserve arr(2)

                dRow = dtSrcPOSizes.Select("SizeID = '" & Trim(arr(0)) & "'")
                If dRow.Length > 0 Then
                    dRow(0).Item("SrcQty") = Val(arr(1))
                    dRow(0).Item("TgtQty") = Val(arr(2))
                End If
            Next
        End Sub
        Private Sub GetPOItemShipToWiseQty()
            Dim i As Integer
            Dim strTemp, arrRow(), arr() As String
            Dim dRow() As DataRow

            strTemp = Trim(Request("hdSaveShipToWiseQty"))
            If Trim(strTemp) = "" Then Exit Sub
            arrRow = Split(strTemp, "|~!")
            If IsNothing(arrRow) Then Exit Sub

            For i = 0 To arrRow.Length - 1
                arr = Split(arrRow(i), "!~|")
                If arr.Length < 3 Then ReDim Preserve arr(2)

                dRow = dtSrcPOShipTo.Select("ShipToID = '" & Trim(arr(0)) & "'")
                If dRow.Length > 0 Then
                    dRow(0).Item("SrcQty") = Val(arr(1))
                    dRow(0).Item("TgtQty") = Val(arr(2))
                End If
            Next
        End Sub
        Private Sub GetPOItemShipToWiseSizeWiseQty()
            Dim i As Integer
            Dim strTemp, arrRow(), arr() As String
            Dim dRow() As DataRow

            strTemp = Trim(Request("hdSaveShipToSizeWiseQty"))
            If Trim(strTemp) = "" Then Exit Sub
            arrRow = Split(strTemp, "|~!")
            If IsNothing(arrRow) Then Exit Sub

            For i = 0 To arrRow.Length - 1
                arr = Split(arrRow(i), "!~|")
                If arr.Length < 4 Then ReDim Preserve arr(3)

                dRow = dtSrcPOShipToSizes.Select("ShipToID = '" & Trim(arr(0)) & "' And SizeID = '" & Trim(arr(1)) & "'")
                If dRow.Length > 0 Then
                    dRow(0).Item("SrcQty") = Val(arr(2))
                    dRow(0).Item("TgtQty") = Val(arr(3))
                End If
            Next
        End Sub
#End Region

#Region " Create a New PO - Move case Only "
        Private Function CreateNewPO(ByVal strOldPOID As String) As String
            Dim strQry, strNewPOID As String
            strNewPOID = CommonFxn.GenerateNewID("POHdr")

            strQry = " Insert into POHdr (pRowID, LocID, CommunityID, POType, Status, " & _
                " BuyerPONo, BuyerPODt, IIPoNo, ReciptDate, VendorIssueDt, OrderType, " & _
                " CompanyID, CustomerID, DeptID, BuyerID, ShipTo, BillTo, CustomerCode, " & _
                " SeasonID, CurrencyID, PurCurrencyID, PriceTermID, PaymentID, PurPaymentID, ShipModeID, " & _
                " ShipmentTerms, PaddingDays, POCatgID, POLevelID, VendorBankID, ForwarderID, " & _
                " CorporateAdd, DelvTgtDt, CancelDt, ExFactory, " & _
                " VendorID, MerchID, MRTeam, TeamID, QRID, LRID, QPAID, " & _
                " ColorID, ContainerID, ContainerSr, LCNo, CBM, Weight, WeightUnit, POCancelReasonID, POCancelReasonDescr, " & _
                " Caption, ShowSetDetails, CertificateOrOriginReq, ShowShipTo, ShowBillTo, PORemarks, PORemarks1, PIRemarks, " & _
                " recUser, recAddUser) " & _
                " Select '" & strNewPOID & "' as pRowID, '" & CommonFxn.ApplicationValues.Item("Location") & "' As LocID, " & _
                " '' As CommunityID, '' As POType, '00' As Status, '' As BuyerPONo, null As BuyerPODt, " & _
                " '" & FrontObject.removeZeros(strNewPOID, 3) & "' As IIPONo, getDate() As ReciptDate, getDate() As VendorIssueDt, OrderType, " & _
                " CompanyID, CustomerID, DeptID, BuyerID, ShipTo, BillTo, CustomerCode, " & _
                " SeasonID, CurrencyID, PurCurrencyID, PriceTermID, PaymentID, PurPaymentID, ShipModeID, " & _
                " ShipmentTerms, PaddingDays, POCatgID, POLevelID, VendorBankID, ForwarderID, " & _
                " CorporateAdd, DelvTgtDt, CancelDt, ExFactory, " & _
                " VendorID, MerchID, MRTeam, TeamID, QRID, LRID, QPAID, " & _
                " ColorID, ContainerID, ContainerSr, LCNo, CBM, Weight, WeightUnit, POCancelReasonID, POCancelReasonDescr, " & _
                " Caption, ShowSetDetails, CertificateOrOriginReq, ShowShipTo, ShowBillTo, PORemarks, PORemarks1, PIRemarks, " & _
                " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' " & _
                " From POHdr " & _
                " Where pRowID = '" & strOldPOID & "' "
            If CommonFxn.ExecuteQuery(strQry, strNewPOID, "Insertion", "POHdr") < 0 Then Return ""
            If Not CommonFxn.CodeGenerationLogic.GenerateNumber(IIf(Val(strPOTypeID) < 50, "21", "31"), strNewPOID) Then Return ""
            Return strNewPOID
        End Function
#End Region

#Region " Save & Get PO Item Header "
        Private Function UpdateSetRecords() As Boolean
            If dtSrcPO.Rows(0).Item("SrcQty") <= 0 Then Return True

            Dim intLoop As Integer
            Dim strQry As String

            ' === Update POItemHdr ==================================================================
            strQry = "Update POItemHdr Set Qty = " & dtSrcPO.Rows(0).Item("SrcQty") & " " & _
                " Where pRowID = '" & strPOSetRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strPOSetRowID, "Move Set (Part)", "POItemHdr") < 0 Then
                ErrorCode2Msg("Could not set the Source Set Qty")
                Return False
            End If

            ' Insert Comments in PO Set(s)
            POFxn.InsertComment("52", strPOSetRowID, strCommentString)
            ' =======================================================================================

            ' === Update Set Qty Beak-up ============================================================
            ' -------- Update Size wise Qty breakup ---------------------------
            For intLoop = 0 To dtSrcPOSizes.Rows.Count - 1
                If dtSrcPOSizes.Rows(intLoop).Item("SrcQty") > 0 Then
                    strQry = "Update POItemHdrSizeDtl Set OrderQty = " & dtSrcPOSizes.Rows(intLoop).Item("SrcQty") & " "
                Else
                    strQry = "Delete POItemHdrSizeDtl "
                End If
                strQry &= " Where POItemHdrID = '" & strPOSetRowID & "' " & _
                        "       And SizeID = '" & Trim(dtSrcPOSizes.Rows(intLoop).Item("SizeID")) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not set Size wise quantity break-up for the Source Set")
                    Return False
                End If
            Next
            '------------------------------------------------------------------

            ' -------- Update Ship To wise Qty breakup ------------------------
            For intLoop = 0 To dtSrcPOShipTo.Rows.Count - 1
                If dtSrcPOShipTo.Rows(intLoop).Item("SrcQty") > 0 Then
                    strQry = "Update POItemHdrShipToDtl Set OrderQty = " & dtSrcPOShipTo.Rows(intLoop).Item("SrcQty") & " "
                Else
                    strQry = "Delete POItemHdrShipToDtl "
                End If
                strQry &= " Where POItemHdrID = '" & strPOSetRowID & "' " & _
                        "       And ShipToID = '" & Trim(dtSrcPOShipTo.Rows(intLoop).Item("ShipToID")) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not set Ship To wise quantity break-up for the Source Set")
                    Return False
                End If
            Next
            '------------------------------------------------------------------

            ' -------- Update Ship To wise Size wise Qty breakup --------------
            For intLoop = 0 To dtSrcPOShipToSizes.Rows.Count - 1
                If dtSrcPOShipToSizes.Rows(intLoop).Item("SrcQty") > 0 Then
                    strQry = "Update POItemHdrShipToSizeDtl Set OrderQty = " & dtSrcPOShipToSizes.Rows(intLoop).Item("SrcQty") & " "
                Else
                    strQry = "Delete POItemHdrShipToSizeDtl "
                End If
                strQry &= " Where POItemHdrID = '" & strPOSetRowID & "' " & _
                        "       And ShipToID = '" & Trim(dtSrcPOShipToSizes.Rows(intLoop).Item("ShipToID")) & "' " & _
                        "       And SizeID = '" & Trim(dtSrcPOShipToSizes.Rows(intLoop).Item("SizeID")) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not set Ship To wise & Size wise quantity break-up for the Source Set")
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            ' =======================================================================================

            ' === Update POItemDtl ==================================================================
            strQry = "Update POItemDtl Set OrderQty = QtySet * " & dtSrcPO.Rows(0).Item("SrcQty") & " " & _
                " Where POItemHdrID = '" & strPOSetRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strPOSetRowID, "Move Set (Part)", "POItemDtl") < 0 Then
                ErrorCode2Msg("Could not set the Source Individual Qty")
                Return False
            End If
            ' =======================================================================================

            Return True
        End Function

        Private Function InsertSetRecords() As Boolean
            If dtSrcPO.Rows(0).Item("TgtQty") <= 0 Then Return True

            Dim intLoop As Integer
            Dim strQry, strNewItemRowID As String
            Dim dtPOItemDtl As DataTable

            ' === Insert POItemHdr ==================================================================
            strNewSetRowID = CommonFxn.GenerateNewID("POItemHdr")
            strQry = " Insert into POItemHdr (pRowID, POID, LocID, ItemID, SizeGroupID, ColorID, Remarks, " & _
                " ItemSet, ItemSetIDs, CustomerItemDescr, CustomerItemRef, CustomerItemRef2, VendorItemRef, BarCodeCaption, UPCNo, " & _
                " Qty, OverPage, Price, AvgPrice, LDP, PurPrice, AvgPurPrice, UnitID, CommissionCustomerPage, CommissionVendorPage, " & _
                " DeliveryDt, ConfirmDelDt, ShipTargetDt, ExFactory, ETD, ExtendedDt, " & _
                " CustomerStoreID, ShipModeID, PortofLoadingID, PortofDischargeID, Destination, InDCDate, InStoreDate, " & _
                " SRID, SOItemDtlID, IDescr, IDimn, CBM, Weight, WeightUnit, ItQtyContainer, " & _
                " IPDescr, IPDimn, IPQty, IPCBM, IPWt, InnerBarCode, InnerBarCodeValue, " & _
                " MPType, OPDescr, OPQty, OPCBM, OPWt, MstPackBarcode, MstPackBarcodeValue, " & _
                " PalletDescr, PalletDimn, PalletQty, PalletCBM, PalletWt, PalletBarCode, PalletBarCodeValue, " & _
                " Status, recDirty, recEnable, recUser ) " & _
                " " & _
                " Select '" & strNewSetRowID & "' As pRowID, " & _
                " '" & IIf(Trim(strTargetPOID) <> "", strTargetPOID, dtSrcPO.Rows(0).Item("POID")) & "' As POID, " & _
                " '" & CommonFxn.ApplicationValues.Item("Location") & "' As LocID, " & _
                " ItemID, SizeGroupID, ColorID, Remarks, " & _
                " ItemSet, ItemSetIDs, CustomerItemDescr, CustomerItemRef, CustomerItemRef2, VendorItemRef, BarCodeCaption, UPCNo, " & _
                " " & dtSrcPO.Rows(0).Item("TgtQty") & " As Qty, OverPage, Price, AvgPrice, LDP, PurPrice, AvgPurPrice, UnitID, " & _
                " CommissionCustomerPage, CommissionVendorPage, " & _
                " DeliveryDt, ConfirmDelDt, ShipTargetDt, ExFactory, ETD, ExtendedDt, " & _
                " CustomerStoreID, ShipModeID, PortofLoadingID, PortofDischargeID, Destination, InDCDate, InStoreDate, " & _
                " SRID, SOItemDtlID, IDescr, IDimn, CBM, Weight, WeightUnit, ItQtyContainer, " & _
                " IPDescr, IPDimn, IPQty, IPCBM, IPWt, InnerBarCode, InnerBarCodeValue, " & _
                " MPType, OPDescr, OPQty, OPCBM, OPWt, MstPackBarcode, MstPackBarcodeValue, " & _
                " PalletDescr, PalletDimn, PalletQty, PalletCBM, PalletWt, PalletBarCode, PalletBarCodeValue, " & _
                " Status, 1, 1, '" & CommonFxn.User.ID & "' " & _
                " From POItemHdr " & _
                " Where pRowID = '" & strPOSetRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strNewSetRowID, "Move Set (Part)", "POItemHdr") < 0 Then
                ErrorCode2Msg("Could not insert Set/Item in PO Item Table")
                Return False
            End If

            ' Insert Comments in PO Set(s)
            POFxn.InsertComment("52", strNewSetRowID, strCommentString)
            ' =======================================================================================

            ' === Insert Set Qty Beak-up ============================================================
            ' -------- Insert Ship To wise Qty breakup ------------------------
            For intLoop = 0 To dtSrcPOShipTo.Rows.Count - 1
                If dtSrcPOShipTo.Rows(intLoop).Item("TgtQty") > 0 Then
                    strNewItemRowID = CommonFxn.GenerateNewID("POItemHdrShipToDtl")
                    strQry = "Insert Into POItemHdrShipToDtl (pRowID, LocID, " & _
                        " POItemHdrID, ShipToID, OrderQty, recDirty, recEnable, recUser) " & _
                        " Values ( '" & strNewItemRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewSetRowID & "', " & _
                        " '" & Trim(dtSrcPOShipTo.Rows(intLoop).Item("ShipToID")) & "', " & _
                        " " & dtSrcPOShipTo.Rows(intLoop).Item("TgtQty") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not set Ship To wise quantity break-up in PO Set Ship To Table")
                        Return False
                    End If
                End If
            Next
            '------------------------------------------------------------------

            ' -------- Insert Size wise Qty breakup ---------------------------
            For intLoop = 0 To dtSrcPOSizes.Rows.Count - 1
                If dtSrcPOSizes.Rows(intLoop).Item("TgtQty") > 0 Then
                    strNewItemRowID = CommonFxn.GenerateNewID("POItemHdrSizeDtl")
                    strQry = "Insert Into POItemHdrSizeDtl (pRowID, LocID, " & _
                        " POItemHdrID, SizeID, OrderQty, Price, PurPrice, recDirty, recEnable, recUser) " & _
                        " Values ( '" & strNewItemRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewSetRowID & "', " & _
                        " '" & Trim(dtSrcPOSizes.Rows(intLoop).Item("SizeID")) & "', " & _
                        " " & dtSrcPOSizes.Rows(intLoop).Item("TgtQty") & ", " & _
                        " " & IIf(dtSrcPOSizes.Rows(intLoop).Item("Price") > 0, "null", dtSrcPOSizes.Rows(intLoop).Item("Price")) & ", " & _
                        " " & IIf(dtSrcPOSizes.Rows(intLoop).Item("PurPrice") > 0, "null", dtSrcPOSizes.Rows(intLoop).Item("PurPrice")) & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not set Size wise quantity break-up in PO Set Size Table")
                        Return False
                    End If
                End If
            Next
            '------------------------------------------------------------------

            ' -------- Insert Inspection Instrunctions ------------------------
            If Not InsertSetInspectionInstrunctions(strPOSetRowID, strNewSetRowID) Then
                Return False
            End If
            '------------------------------------------------------------------

            ' -------- Insert Product Specification ---------------------------
            If Not InsertSetProductSpecification(strPOSetRowID, strNewSetRowID) Then
                Return False
            End If
            '------------------------------------------------------------------

            ' -------- Insert Ship To wise & Size wise Qty breakup ------------
            For intLoop = 0 To dtSrcPOShipToSizes.Rows.Count - 1
                If dtSrcPOShipToSizes.Rows(intLoop).Item("TgtQty") > 0 Then
                    strNewItemRowID = CommonFxn.GenerateNewID("POItemHdrShipToSizeDtl")
                    strQry = "Insert Into POItemHdrShipToSizeDtl (pRowID, LocID, " & _
                        " POItemHdrID, ShipToID, SizeID, OrderQty, recDirty, recEnable, recUser) " & _
                        " Values ( '" & strNewItemRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewSetRowID & "', " & _
                        " '" & Trim(dtSrcPOShipToSizes.Rows(intLoop).Item("ShipToID")) & "', " & _
                        " '" & Trim(dtSrcPOShipToSizes.Rows(intLoop).Item("SizeID")) & "', " & _
                        " " & dtSrcPOShipToSizes.Rows(intLoop).Item("TgtQty") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not set Ship To wise & Size wise quantity break-up in PO Set Ship To / Size Table")
                        Return False
                    End If
                End If
            Next
            '------------------------------------------------------------------
            ' =======================================================================================

            ' === Insert POItemDtl ==================================================================
            ' -------- Load Item Details ---------------------------------------
            strQry = " Select pRowID, ItemID, ISNULL(ColorID,'') As ColorID, " & _
                " QtySet, OrderQty, ItemPrice, StartDt, EndDt, TnAAddDt, TnARemarks, " & _
                " ISNULL(DBKCommodityID,'') As DBKCommodityID, ISNULL(VATwForm,0) As VATwForm, " & _
                " ISNULL(VATwoForm,0) As VATwoForm, ISNULL(CSTwForm,0) As CSTwForm, ISNULL(CSTwoForm,0) As CSTwoForm " & _
                " From POItemDtl " & _
                " Where POItemHdrID = '" & strPOSetRowID & "' "
            Dataset = CommonFxn.GetData(strQry)
            dtPOItemDtl = Dataset.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Item Details ------------------------------------
            For intLoop = 0 To dtPOItemDtl.Rows.Count - 1
                strNewItemRowID = CommonFxn.GenerateNewID("POItemDTL")
                strQry = "Insert into POItemDtl (pRowID, LocID, POItemHdrID, ItemID, ColorID, " & _
                    " QtySet, OrderQty, ItemPrice, StartDt, EndDt, TnAAddDt, TnARemarks, " & _
                    " DBKCommodityID, VATwForm, VATwoForm, CSTwForm, CSTwoForm, " & _
                    " recDirty, recEnable, recUser) " & _
                    " Values ( '" & strNewItemRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSetRowID & "', " & _
                    " '" & dtPOItemDtl.Rows(intLoop).Item("ItemID") & "', " & _
                    " " & IIf(Trim(dtPOItemDtl.Rows(intLoop).Item("ColorID")) = "", "null", "'" & Trim(dtPOItemDtl.Rows(intLoop).Item("ColorID")) & "'") & ", " & _
                    " " & dtPOItemDtl.Rows(intLoop).Item("QtySet") & ", " & _
                    " " & (dtPOItemDtl.Rows(intLoop).Item("QtySet") * dtSrcPO.Rows(0).Item("TgtQty")) & ", " & _
                    " " & dtPOItemDtl.Rows(intLoop).Item("ItemPrice") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemDtl.Rows(intLoop).Item("StartDt"), intDtFormat), intDtFormat) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemDtl.Rows(intLoop).Item("EndDt"), intDtFormat), intDtFormat) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemDtl.Rows(intLoop).Item("TnAAddDt"), intDtFormat), intDtFormat) & ", " & _
                    " '" & Replace(dtPOItemDtl.Rows(intLoop).Item("TnARemarks"), "'", "''") & "', " & _
                    " " & IIf(Trim(dtPOItemDtl.Rows(intLoop).Item("DBKCommodityID")) = "", "null", "'" & Trim(dtPOItemDtl.Rows(intLoop).Item("DBKCommodityID")) & "'") & ", " & _
                    " " & IIf(dtPOItemDtl.Rows(intLoop).Item("VATwForm") > 0, dtPOItemDtl.Rows(intLoop).Item("VATwForm"), "null") & ", " & _
                    " " & IIf(dtPOItemDtl.Rows(intLoop).Item("VATwoForm") > 0, dtPOItemDtl.Rows(intLoop).Item("VATwForm"), "null") & ", " & _
                    " " & IIf(dtPOItemDtl.Rows(intLoop).Item("CSTwForm") > 0, dtPOItemDtl.Rows(intLoop).Item("VATwForm"), "null") & ", " & _
                    " " & IIf(dtPOItemDtl.Rows(intLoop).Item("CSTwoForm") > 0, dtPOItemDtl.Rows(intLoop).Item("VATwForm"), "null") & ", " & _
                    " 1, 1, '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry, strNewSetRowID & "|" & strNewItemRowID, "PO Item Insertion", "POItemDTL") < 0 Then
                    ErrorCode2Msg("Could not Insert Item Break-up in PO Item Detail Table")
                    Return False
                End If
                If Not InsertPOTnA(dtPOItemDtl.Rows(intLoop).Item("pRowID"), strNewItemRowID) Then
                    Return False
                End If
                If Not InsertSizeMapping(dtPOItemDtl.Rows(intLoop).Item("pRowID"), strNewItemRowID, strNewSetRowID) Then
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            ' =======================================================================================
            Return True
        End Function
        Private Function InsertSetInspectionInstrunctions(ByVal strPOItemHdrID As String, ByVal strNewItemHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSzHdrRowID As String
            Dim dtCritical As DataTable

            ' -------- Load Inspection Instrunctions --------------------------
            strQry = " Select pRowID, DefectDescr, ISNULL(ActivityID,'') As ActivityID, IsCritical, IsMajor, IsMinor " & _
                " FROM POItemHdrCritical " & _
                " Where POItemHdrID = '" & strPOItemHdrID & "' Order by pRowID "
            DataSet = CommonFxn.GetData(strQry)
            dtCritical = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Inspection Instrunctions ------------------------
            For intLoop = 0 To dtCritical.Rows.Count - 1
                strNewSzHdrRowID = CommonFxn.GenerateNewID("POItemHdrCritical")
                strQry = "Insert into POItemHdrCritical ( pRowID, LocID, POItemHdrID, DefectDescr, ActivityID, " & _
                    " IsCritical, IsMajor, IsMinor, recDirty, recEnable, recAddUser, recUser) " & _
                    " Values ( '" & strNewSzHdrRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewItemHdrID & "', " & _
                    " '" & Replace(Trim(dtCritical.Rows(intLoop).Item("DefectDescr")), "'", "''") & "', " & _
                    " " & IIf(Trim(dtCritical.Rows(intLoop).Item("ActivityID")) = "", "NULL", "'" & Trim(dtCritical.Rows(intLoop).Item("ActivityID")) & "'") & ", " & _
                    " " & Val(dtCritical.Rows(intLoop).Item("IsCritical")) & ", " & _
                    " " & Val(dtCritical.Rows(intLoop).Item("IsMajor")) & ", " & _
                    " " & Val(dtCritical.Rows(intLoop).Item("IsMinor")) & ", " & _
                    " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function InsertSetProductSpecification(ByVal strPOItemHdrID As String, ByVal strNewItemHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSzHdrRowID As String
            Dim dtCritical As DataTable

            ' -------- Load Product Specification -----------------------------
            strQry = " Select pRowID, ProdSpecsID, Descr " & _
                " FROM POItemHdrProdSpecs " & _
                " Where POItemHdrID = '" & strPOItemHdrID & "' AND ProdSpecsID is not null Order by pRowID "
            Dataset = CommonFxn.GetData(strQry)
            dtCritical = Dataset.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Product Specification ---------------------------
            For intLoop = 0 To dtCritical.Rows.Count - 1
                strNewSzHdrRowID = CommonFxn.GenerateNewID("POItemHdrProdSpecs")
                strQry = "Insert into POItemHdrProdSpecs ( pRowID, LocID, POItemHdrID, ProdSpecsID, Descr, " & _
                    " recDirty, recEnable, recAddUser, recUser) " & _
                    " Values ( '" & strNewSzHdrRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewItemHdrID & "', " & _
                    " " & IIf(Trim(dtCritical.Rows(intLoop).Item("ProdSpecsID")) = "", "NULL", "'" & Trim(dtCritical.Rows(intLoop).Item("ProdSpecsID")) & "'") & ", " & _
                    " '" & Replace(Trim(dtCritical.Rows(intLoop).Item("Descr")), "'", "''") & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Generate PO TnA Records "
        Private Function InsertPOTnA(ByVal strPOItemDtID As String, ByVal strNewItemDtID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewTnARowID, strSubTeamID As String
            Dim dtPOItemTnA As DataTable
            Dim blnActualSys As Boolean

            blnActualSys = CommonFxn.GetOption("301016014")
            ' -------- Load TnA ------------------------------------------------
            strQry = " Select pRowID, LocID, ActivityID, NotRqd, RqdForSalesOrder, RqdForPurchaseOrder, " & _
                " StartsysEstimated, sysEstimated, StartEstimatedDt, EstimatedDt, " & _
                " StartActualDt, ActualDt, SubTeamType, SubTeamID, " & _
                " ISNULL(SubActDueID,'') AS SubActDueID, SubActEstimatedDt, Remarks " & _
                " From POTnA " & _
                " Where POItemDtlRowID = '" & strPOItemDtID & "' "
            Dataset = CommonFxn.GetData(strQry)
            dtPOItemTnA = Dataset.Tables(0)
            '------------------------------------------------------------------

            ' -------- Check Target PO Teams ----------------------------------
            'If Trim(strTargetPOID) <> "" And dtTgtPO.Rows.Count > 0 Then
            '    strQry = ""
            '    If Trim(dtTgtPO.Rows(0).Item("LRID")) = "" And Trim(dtSrcPO.Rows(0).Item("LRID")) <> "" Then
            '        dtTgtPO.Rows(0).Item("LRID") = Trim(dtSrcPO.Rows(0).Item("LRID"))
            '        strQry &= IIf(Trim(strQry) = "", "", ", ") & " LRID = '" & Trim(dtSrcPO.Rows(0).Item("LRID")) & "' "
            '    End If
            '    If Trim(dtTgtPO.Rows(0).Item("QRID")) = "" And Trim(dtSrcPO.Rows(0).Item("QRID")) <> "" Then
            '        dtTgtPO.Rows(0).Item("QRID") = Trim(dtSrcPO.Rows(0).Item("QRID"))
            '        strQry &= IIf(Trim(strQry) = "", "", ", ") & " QRID = '" & Trim(dtSrcPO.Rows(0).Item("QRID")) & "' "
            '    End If
            '    If Trim(dtTgtPO.Rows(0).Item("QPAID")) = "" And Trim(dtSrcPO.Rows(0).Item("QPAID")) <> "" Then
            '        dtTgtPO.Rows(0).Item("QPAID") = Trim(dtSrcPO.Rows(0).Item("QPAID"))
            '        strQry &= IIf(Trim(strQry) = "", "", ", ") & " QPAID = '" & Trim(dtSrcPO.Rows(0).Item("QPAID")) & "' "
            '    End If
            '    If Trim(strQry) <> "" Then
            '        strQry = "Update POHdr set " & strQry & " " & _
            '            " Where pRowID = '" & Trim(strTargetPOID) & "' "
            '        If CommonFxn.ExecuteQuery(strQry, strTargetPOID, "Update", "POHdr") < 0 Then
            '            ErrorCode2Msg("Could not set Target POs teams")
            '            Return False
            '        End If
            '    End If
            'End If
            '------------------------------------------------------------------

            ' -------- Insert TnA ---------------------------------------------
            For intLoop = 0 To dtPOItemTnA.Rows.Count - 1
                If dtTgtPO.Rows.Count < 1 Then
                    strSubTeamID = Trim(dtPOItemTnA.Rows(intLoop).Item("SubTeamID"))
                Else
                    If Trim(dtPOItemTnA.Rows(intLoop).Item("SubTeamType")) = "02" And Trim(dtTgtPO.Rows(0).Item("LRID")) <> "" Then
                        strSubTeamID = Trim(dtTgtPO.Rows(0).Item("LRID"))
                    ElseIf Trim(dtPOItemTnA.Rows(intLoop).Item("SubTeamType")) = "03" And Trim(dtTgtPO.Rows(0).Item("QRID")) <> "" Then
                        strSubTeamID = Trim(dtTgtPO.Rows(0).Item("QRID"))
                    ElseIf Trim(dtPOItemTnA.Rows(intLoop).Item("SubTeamType")) = "04" And Trim(dtTgtPO.Rows(0).Item("QPAID")) <> "" Then
                        strSubTeamID = Trim(dtTgtPO.Rows(0).Item("QPAID"))
                    Else
                        strSubTeamID = Trim(dtTgtPO.Rows(0).Item("MRTeam"))
                    End If
                End If

                strNewTnARowID = CommonFxn.GenerateNewID("POTnA")
                strQry = "Insert into POTnA (pRowID, LocID, POItemDtlRowID, ActivityID, NotRqd, RqdForSalesOrder, RqdForPurchaseOrder, " & _
                    " StartsysEstimated, sysEstimated, StartEstimatedDt, EstimatedDt, StartActualDt, ActualDt, " & _
                    " SubTeamType, SubTeamID, SubActDueID, SubActEstimatedDt, Remarks, recDirty, recEnable, recUser) " & _
                    " Values ( '" & strNewTnARowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewItemDtID & "', " & _
                    " '" & dtPOItemTnA.Rows(intLoop).Item("ActivityID") & "', " & _
                    " " & dtPOItemTnA.Rows(intLoop).Item("NotRqd") & ", " & _
                    " " & dtPOItemTnA.Rows(intLoop).Item("RqdForSalesOrder") & ", " & _
                    " " & dtPOItemTnA.Rows(intLoop).Item("RqdForPurchaseOrder") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("StartsysEstimated"), intDtFormat), intDtFormat) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("sysEstimated"), intDtFormat), intDtFormat) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("StartEstimatedDt"), intDtFormat), intDtFormat) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("EstimatedDt"), intDtFormat), intDtFormat) & ", "
                If Not blnActualSys And UCase(Mid(dtPOItemTnA.Rows(intLoop).Item("ActivityID"), 1, 3)) = "SYS" Then
                    strQry &= " null, null, "
                Else
                    strQry &= " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("StartActualDt"), intDtFormat), intDtFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("ActualDt"), intDtFormat), intDtFormat) & ", "
                End If
                strQry &= " '" & dtPOItemTnA.Rows(intLoop).Item("SubTeamType") & "', " & _
                    " " & IIf(Trim(strSubTeamID) = "", "null", "'" & Trim(strSubTeamID) & "'") & ", " & _
                    " " & IIf(Trim(dtPOItemTnA.Rows(intLoop).Item("SubActDueID")) = "", "NULL", "'" & Trim(dtPOItemTnA.Rows(intLoop).Item("SubActDueID")) & "'") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemTnA.Rows(intLoop).Item("SubActEstimatedDt"), intDtFormat), intDtFormat) & ", " & _
                    " '" & Replace(dtPOItemTnA.Rows(intLoop).Item("Remarks"), "'", "''") & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry, strNewTnARowID, "Insertion", "POTnA") < 0 Then
                    ErrorCode2Msg("Could not Insert the dates of Activity Calendar")
                    Return False
                End If

                If Not POFxn.CopyComments("41", dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID) Then
                    ErrorCode2Msg("Could not copy Activity Comments")
                    Return False
                End If

                If Not POFxn.CopyEnclosures("41", dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID, True) Then
                    ErrorCode2Msg("Could not copy Activity Enclosures")
                    Return False
                End If

                If Not POFxn.CopyPOTnATargetRevision(dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID) Then
                    ErrorCode2Msg("Could not copy Activity Target Revision")
                    Return False
                End If

                If Not POFxn.CopyPOTnASubActDtl(dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID) Then
                    ErrorCode2Msg("Could not copy Sub Activity Details")
                    Return False
                End If


                If Not POFxn.CopyPOTnACheckList(dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID) Then
                    ErrorCode2Msg("Could not copy Activity Check List")
                    Return False
                End If

                If Not POFxn.CopyProductionFeedback(dtPOItemTnA.Rows(intLoop).Item("pRowID"), strNewTnARowID) Then
                    ErrorCode2Msg("Could not copy Activity Production Feedback")
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Create Size Mapping Records for PO Item Matrix "
        Private Function InsertSizeMapping(ByVal strPOItemDtID As String, ByVal strNewItemDtID As String, ByVal strNewItemHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSzDtlRowID As String
            Dim dtPOItemSzDtl As DataTable

            ' -------- Load Size Mapping --------------------------------------
            strQry = " Select ISNULL(SetSizeID,'') As SetSizeID, ItemSizeID from POItemDtlSizeDtl " & _
                " Where POItemDtlID = '" & strPOItemDtID & "' "
            Dataset = CommonFxn.GetData(strQry)
            dtPOItemSzDtl = Dataset.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Size Mapping ------------------------------------
            For intLoop = 0 To dtPOItemSzDtl.Rows.Count - 1
                strNewSzDtlRowID = CommonFxn.GenerateNewID("POItemDtlSizeDtl")
                strQry = "Insert into POItemDtlSizeDtl (pRowID, LocID, POItemHdrID, POItemDtlID, " & _
                    " SetSizeID, ItemSizeID, recDirty, recEnable, recUser) " & _
                    " Values ( '" & strNewSzDtlRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewItemHdrID & "', '" & strNewItemDtID & "', " & _
                    " " & IIf(Trim(dtPOItemSzDtl.Rows(intLoop).Item("SetSizeID")) = "", "null", "'" & Trim(dtPOItemSzDtl.Rows(intLoop).Item("SetSizeID")) & "'") & ", " & _
                    " '" & Trim(dtPOItemSzDtl.Rows(intLoop).Item("ItemSizeID")) & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Insert Size Mapping")
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function


#End Region

#Region " Create Deliver Extension Records for PO "
        Private Function InsertDeliverExt(ByVal strPOItemDtID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strDlyExtRowID As String
            Dim dtPOItemDelDtl As DataTable

            ' -------- Load Delibvery Extension --------------------------------------
            strQry = " Select ExtendedDt, ExFactory, ISNULL(ExtnRemarks,'') As ExtnRemarks from POItemHdrDeliveryExtension" & _
                " Where POItemHdrID = '" & strPOItemDtID & "' "
            Dataset = CommonFxn.GetData(strQry)
            dtPOItemDelDtl = Dataset.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Delivery Ext. Mapping ------------------------------------
            For intLoop = 0 To dtPOItemDelDtl.Rows.Count - 1
                strDlyExtRowID = CommonFxn.GenerateNewID("POItemHdrDeliveryExtension")
                strQry = " Insert into POItemHdrDeliveryExtension (pRowID, LocID, POItemHdrID, " & _
                    " ExtendedDt, ExFactory, ExtnRemarks, " & _
                    " recDirty, recEnable, recUser) " & _
                    " values( '" & strDlyExtRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSetRowID & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemDelDtl.Rows(intLoop).Item("ExtendedDt"), intDtFormat), intDtFormat) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPOItemDelDtl.Rows(intLoop).Item("ExFactory"), intDtFormat), intDtFormat) & ", " & _
                    " '" & Replace(Trim(dtPOItemDelDtl.Rows(intLoop).Item("ExtnRemarks")), "'", "''") & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Insert Delivery Extension!!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Version - 1 "
        Public Sub DisplayPOItemQtyDetailV1()
            Dim intLoop As Integer
            Dim dblSrcQty, dblTgtQty As Double

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")

            If dtSrcPO.Rows(0).Item("SizeGroupID") <> "" And dtSrcPOSizes.Rows.Count > 0 Then
                dblSrcQty = 0 : dblTgtQty = 0
                For intLoop = 0 To dtSrcPOSizes.Rows.Count - 1
                    dblSrcQty += dtSrcPOSizes.Rows(intLoop).Item("OrderQty")
                    dblTgtQty += 0
                    Response.Write("<tr>")
                    Response.Write("<td width='3%'>&nbsp;</td>")
                    Response.Write("<td width='23%' align=right valign=middle class='questext2'>")
                    Response.Write("" & dtSrcPOSizes.Rows(intLoop).Item("SizeGroupDescr") & ":&nbsp;")
                    Response.Write("<input type='hidden' name='hdSizeID' id='hdSizeID' value='" & dtSrcPOSizes.Rows(intLoop).Item("SizeID") & "' />")
                    Response.Write("</td>")
                    Response.Write("<td width='22%' align=left valign=middle class='questext2'>")
                    Response.Write("<input type='hidden' name='txtSzSetQty' id='txtSzSetQty' value='" & dtSrcPOSizes.Rows(intLoop).Item("OrderQty") & "' />")
                    Response.Write("<input type='text' name='txtSzSrcQty' id='txtSzSrcQty' readOnly value='" & Format(dtSrcPOSizes.Rows(intLoop).Item("OrderQty"), "0") & "' class='InputBorder questext2' style='width:70px;Text-Align:Right' />")
                    Response.Write("</td>")
                    Response.Write("<td width='4%' class='GroupBorderLeft'>&nbsp;</td>")
                    Response.Write("<td width='23%' align=right valign=middle class='questext2'>")
                    Response.Write("" & dtSrcPOSizes.Rows(intLoop).Item("SizeGroupDescr") & ":&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td width='22%' align=left valign=middle class='questext2'>")
                    Response.Write("<input type='text' name='txtSzTgtQty' id='txtSzTgtQty' value='0' class='InputBorder questext2' style='width:70px;Text-Align:Right' onblur='checkTgtQty(" & intLoop & ")' TabIndex='" & (10 + intLoop) & "' />")
                    Response.Write("</td>")
                    Response.Write("<td width='3%'>&nbsp;</td>")
                    Response.Write("</tr>")
                Next
                Response.Write("<tr>")
                Response.Write("<td width='3%'>&nbsp;</td>")
                Response.Write("<td width='23%' align=right valign=middle class='questext2 Bold'>Total:&nbsp;</td>")
                Response.Write("<td width='22%' align=left valign=middle class='questext2'>")
                Response.Write("<input type='text' name='txtSrcQty' id='txtSrcQty' readOnly value='" & Format(dblSrcQty, "0") & "' class='InputBorder questext2 Bold XXSmall' style='width:70px;Text-Align:Right' />")
                Response.Write("</td>")
                Response.Write("<td width='4%' class='GroupBorderLeft'>&nbsp;</td>")
                Response.Write("<td width='23%' align=right valign=middle class='questext2 Bold'>Total:&nbsp;</td>")
                Response.Write("<td width='22%' align=left valign=middle class='ErrorMessage'>")
                Response.Write("<input type='text' name='txtTgtQty' id='txtTgtQty' readOnly value='" & Format(dblTgtQty, "0") & "' class='InputBorder questext2 Bold XXSmall' style='width:70px;Text-Align:Right' />")
                Response.Write("</td>")
                Response.Write("<td width='3%'>&nbsp;</td>")
                Response.Write("</tr>")

            Else
                Response.Write("<tr>")
                Response.Write("<td width='3%'>&nbsp;</td>")
                Response.Write("<td width='23%' align=right valign=middle class='questext2'>Qty:&nbsp;</td>")
                Response.Write("<td width='22%' align=left valign=middle class='questext2'>")
                Response.Write("<input type='text' name='txtSrcQty' id='txtSrcQty' readOnly value='" & Format(dtSrcPO.Rows(0).Item("OrderQty"), "0") & "' class='InputBorder questext2' style='width:70px;Text-Align:Right' />")
                Response.Write("</td>")
                Response.Write("<td width='4%' class='GroupBorderLeft'>&nbsp;</td>")
                Response.Write("<td width='23%' align=right valign=middle class='ErrorMessage'>Specify Qty:&nbsp;</td>")
                Response.Write("<td width='22%' align=left valign=middle class='ErrorMessage'>")
                Response.Write("<input type='text' name='txtTgtQty' id='txtTgtQty' value='0' class='InputBorder questext2' style='width:70px;Text-Align:Right' onblur='checkTgtQty(-1)' />")
                Response.Write("</td>")
                Response.Write("<td width='3%'>&nbsp;</td>")
                Response.Write("</tr>")
            End If

            Response.Write("<tr><td colspan='7' class='FourPX BorderTop'>&nbsp;</td></tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='7' align=center valign=bottom>")
            Response.Write("<input type='button' name='btnSave' id='btnSave' value='Click here to " & IIf(Trim(strTargetPOID) = "", "Split", "Move") & "' onclick='callSubmit()' class='InputButtonBorder XXSmall' style='WIDTH: 160px; HEIGHT: 20px' TabIndex='50' />")
            Response.Write("</td></tr>")
            Response.Write("<tr><td colspan='7' class='FourPX GroupBorderBottom'>&nbsp;</td></tr>")
            Response.Write("<tr><td colspan='7' class='silver XXSmall Italic' height='20'>&nbsp;All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</td></tr>")

            Response.Write("</table>")
        End Sub
        Private Sub btnSubmit_ServerClickV1(ByVal sender As Object, ByVal e As System.EventArgs)
            Dim intLoop As Integer
            Dim strQry, arrSrcQty(), arrTgtQty(), arrSizeID(), strOldPONo, strNewPONo As String
            Dim dblSrcQty, dblTgtQty As Double

            dblSrcQty = Val(Request("txtSrcOrderQty"))
            dblTgtQty = Val(Request("txtTgtOrderQty"))
            arrSizeID = Request.Form.GetValues("hdSizeID")
            arrSrcQty = Request.Form.GetValues("txtSzSrcQty")
            arrTgtQty = Request.Form.GetValues("txtSzTgtQty")
            strOldPONo = "" : strNewPONo = ""
            ' --- Build Comment String ---------------------------------------------------------
            ' Item & Units
            strCommentString = IIf(Trim(strTargetPOID) = "", "Spliting", "Moving") & " Item No. "
            If Trim(dtSrcPO.Rows(0).Item("SetItemID")) = "" Then
                strCommentString &= Trim(dtSrcPO.Rows(0).Item("ItemSet"))
            Else
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strCommentString &= Trim(dtSrcPO.Rows(0).Item("ItemNo"))
                Else
                    strCommentString &= Trim(FrontObject.removeZeros(dtSrcPO.Rows(0).Item("ItemNo"), 2))
                End If
            End If
            If Trim(dtSrcPO.Rows(0).Item("SetColorDescr")) <> "" Then strCommentString &= " (" & Trim(dtSrcPO.Rows(0).Item("SetColorDescr")) & ")"
            strCommentString &= ", quantity " & Format(dblTgtQty, "##,##0.##") & IIf(dblSrcQty > 0, " of " & Format(dblSrcQty + dblTgtQty, "##,##0.##"), "") & " unit(s) "

            If Trim(strTargetPOID) <> "" Then
                ' From PO
                If Trim(dtSrcPO.Rows(0).Item("BuyerPONo")) = "" Then
                    strOldPONo = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " " & Trim(dtSrcPO.Rows(0).Item("IIPONo"))
                Else
                    strOldPONo = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. " & Trim(dtSrcPO.Rows(0).Item("BuyerPONo"))
                End If
                strCommentString &= " from " & strOldPONo

                ' To PO
                If dtTgtPO.Rows.Count < 1 Then
                    strNewPONo = "New PO No. ##NEWPO## "
                Else
                    If Trim(dtSrcPO.Rows(0).Item("BuyerPONo")) = "" Then
                        strNewPONo = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " " & Trim(dtTgtPO.Rows(0).Item("IIPONo"))
                    Else
                        strNewPONo = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. " & Trim(dtTgtPO.Rows(0).Item("BuyerPONo"))
                    End If
                End If
                strCommentString &= " to " & strNewPONo
            End If
            ' ----------------------------------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' --- If Move to a NEW PO, Create the PO -------------------------------------------
            If Trim(strTargetPOID) = "NEWPO" Then
                strTargetPOID = CreateNewPO(dtSrcPO.Rows(0).Item("POID"))
                If Trim(strTargetPOID) = "" Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    strTargetPOID = "NEWPO"
                    ErrorCode2Msg("Could not Create a New Purchase Order!!")
                    Exit Sub
                End If
                strCommentString = Replace(strCommentString, "##NEWPO##", FrontObject.removeZeros(strTargetPOID, 3))
                strNewPONo = Replace(strNewPONo, "##NEWPO##", FrontObject.removeZeros(strTargetPOID, 3))
            End If
            ' ----------------------------------------------------------------------------------

            ' --- Insert Comments in PO(s) -----------------------------------------------------
            POFxn.InsertComment("51", dtSrcPO.Rows(0).Item("POID"), strCommentString)
            If Trim(strTargetPOID) <> "" Then POFxn.InsertComment("51", strTargetPOID, strCommentString)
            ' ----------------------------------------------------------------------------------

            ' --- Update Modification Log ------------------------------------------------------
            If Trim(strTargetPOID) <> "" Then   ' Move
                POFxn.InsertModLog("042", strPOSetRowID, "POItemHdr", "Style is moved from " & strOldPONo & " to " & strNewPONo & "")
            Else                                ' Split
                POFxn.InsertModLog("043", strPOSetRowID, "POItemHdr", Format(dblTgtQty, "##,##0.##") & " of " & Format(dblSrcQty + dblTgtQty, "##,##0.##") & " unit(s) are splitted")
            End If
            ' ----------------------------------------------------------------------------------

            ' --- If Move Full, Update PO ID in POItemHdr --------------------------------------
            If Trim(strTargetPOID) <> "" And dblSrcQty <= 0 Then       ' If Move Full
                strQry = "Update POItemHdr Set POID = '" & Trim(strTargetPOID) & "' " & _
                    " Where pRowID = '" & strPOSetRowID & "' "
                If CommonFxn.ExecuteQuery(strQry, strPOSetRowID, "Move Set (Full)", "POItemHdr") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not move the item to another PO")
                    Exit Sub
                End If
                CommonFxn.ExecuteQuery("Commit Tran")
                ErrorCode2Msg("")
                intCloseMe = 2

                ' Insert Comments in PO Set(s)
                POFxn.InsertComment("52", strPOSetRowID, strCommentString)
                Exit Sub
            End If
            ' ----------------------------------------------------------------------------------

            ' --- If Split Or Move Part, Update Set Qty in Source ------------------------------
            If dblSrcQty > 0 Then
                ' Update POItemHdr 
                strQry = "Update POItemHdr Set Qty = " & dblSrcQty & " " & _
                    " Where pRowID = '" & strPOSetRowID & "' "
                If CommonFxn.ExecuteQuery(strQry, strPOSetRowID, "Move Set (Part)", "POItemHdr") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not set the Source Set Qty")
                    Exit Sub
                End If

                ' Update POItemHdrSizeDtl 
                If Not IsNothing(arrSizeID) Then
                    For intLoop = 0 To arrSizeID.Length - 1
                        If Val(arrSrcQty(intLoop)) > 0 Then
                            strQry = "Update POItemHdrSizeDtl Set OrderQty = " & Val(arrSrcQty(intLoop)) & " "
                        Else
                            strQry = "Delete POItemHdrSizeDtl "
                        End If
                        strQry &= " Where POItemHdrID = '" & strPOSetRowID & "' " & _
                                "       And SizeID = '" & Trim(arrSizeID(intLoop)) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not set Size break-up for the Source Set")
                            Exit Sub
                        End If
                    Next
                End If

                ' Update POItemDtl
                strQry = "Update POItemDtl Set OrderQty = QtySet * " & dblSrcQty & " " & _
                    " Where POItemHdrID = '" & strPOSetRowID & "' "
                If CommonFxn.ExecuteQuery(strQry, strPOSetRowID, "Move Set (Part)", "POItemDtl") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not set the Source Individual Qty")
                    Exit Sub
                End If

                ' Insert Comments in PO Set(s)
                POFxn.InsertComment("52", strPOSetRowID, strCommentString)
            End If
            ' ----------------------------------------------------------------------------------

            ' --- If Split Or Move Part, Insert Target Records ---------------------------------
            'If dblTgtQty > 0 Then
            '    If Not InsertSetRecords(IIf(Trim(strTargetPOID) <> "", strTargetPOID, dtSrcPO.Rows(0).Item("POID")), dblTgtQty, arrSizeID, arrTgtQty) Then
            '        CommonFxn.ExecuteQuery("Rollback Tran")
            '        Exit Sub
            '    End If
            'End If
            ' ----------------------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            strNewPOID = IIf(Trim(strTargetPOID) <> "", strTargetPOID, dtSrcPO.Rows(0).Item("POID"))
            ErrorCode2Msg("")
            intCloseMe = 1
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POSplitMove,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('POSPLITMOVE', POSplitMove, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
