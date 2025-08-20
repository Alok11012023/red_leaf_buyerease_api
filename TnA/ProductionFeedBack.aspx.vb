Namespace BuyerEaseBH

    Partial Class ProductionFeedBack
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtItemHdr, dtItemSize, dtProdLog As New DataTable

        Public strOptionID, strPOTnARowID, strPOTypeID, strPOTypeDescr, strImageFileName, strValue As String
        Public intDtFormat, intMode, intFormMode, intRefreshParent, intCloseMe As Integer
        Public IsProcrement, blnShowCustomer, blnShowVendor, blnShowRate As Boolean
        Private blnCanAdd, blnCanEdit, blnCanDelete, IsPOApprovalEnabled, blnShowImage As Boolean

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
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strPOTnARowID = Trim(Request("POTnARowID"))
            intFormMode = Val(Request("hdFormMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg("")

            If Not Page.IsPostBack And intMode > 0 And dtProdLog.Rows.Count < 1 Then intFormMode = 1
            Me.Title = IIf(IsProcrement, "Procurement", "Production") & " FeedBack"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Function LoadData() As Boolean
            Dim strSql As String

            ' ============== Load Data =====================================================================
            ' ------ Load PO Details ------------------------------------------------
            strSql = " Select POHdr.pRowID As POID, POHdr.POType, " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.IIPONo, POHdr.ReciptDate, " & _
                " POHdr.OrderType, POHdr.Status, POItemHdr.Status As ItemStatus, " & _
                " POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                " POHdr.VendorID, vend.DisplayName As VendorName, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(POHdr.QRID,'') As QRID, " & _
                " ISNULL(POHdr.LRID,'') As LRID, ISNULL(POHdr.QPAID,'') As QPAID, " & _
                " " & _
                " POItemHdr.pRowID As POItemHdrRowID, " & _
                " ISNULL(POItemHdr.ItemID,'') As SetItemID, ISNULL(itmSet.ItemNo,'') As SetItemNo, " & _
                " ISNULL(itm.ImageName,'') as ImageName, " & _
                " ISNULL(POItemHdr.ColorID,'') As SetColorID, ISNULL(gdHdrClr.MainDescr,'') As SetColorDescr, " & _
                " ISNULL(POItemHdr.ItemSet,'') As ItemSet, POItemHdr.CustomerItemRef, POItemHdr.CustomerItemDescr, " & _
                " POItemHdr.VendorItemRef, POItemHdr.BarCodeCaption+' '+ POItemHdr.UPCNo as UPCNo, ISNULL(POItemHdr.SizeGroupID,'') As SizeGroupID, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                " " & _
                " POItemDtl.pRowID As POItemDtlRowID, POItemDtl.EndDt, " & _
                " ISNULL(POItemDtl.ItemID,'') As ItemID, ISNULL(itm.ItemNo,'') As ItemNo, ISNULL(itm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(POItemDtl.ColorID,'') As ColorID, ISNULL(gdClr.MainDescr,'') As ColorDescr, " & _
                " ISNULL(itm.TnAID,'') As TnAID, ISNULL(TnAMst.ProdRoute,'') As TnADescr, " & _
                " POItemDtl.QtySet As QtySet, (POItemDtl.QtySet * POItemHdr.Qty) As ItemQty, POItemHdr.Qty As SetQty, " & _
                " " & _
                " POTnA.pRowID As POItemDtlRowID, ISNULL(gdAct.numVal3,0) As ActivityType, " & _
                " ISNULL(POTnA.ActivityID,'') As ActivityID, ISNULL(gdAct.MainDescr,'') As ActivityDescr, " & _
                " ISNULL(POTnA.ItemType,'') As ItemType, ISNULL(sys.MainDescr,'') As ItemTypeDescr, " & _
                " ISNULL(POTnA.MaterialID,'') As MaterialID, " & _
                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Or ISNULL(POTnA.AddOnInfo,'') <> '' Then ' [' Else '' End) " & _
                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Then ISNULL(mm.ItemDescr,'') Else '' End)  " & _
                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' AND ISNULL(POTnA.AddOnInfo,'') <> '' Then ' - ' Else '' End) " & _
                "      + (Case When ISNULL(POTnA.AddOnInfo,'') <> '' Then ISNULL(POTnA.AddOnInfo,'') Else '' End)  " & _
                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Or ISNULL(POTnA.AddOnInfo,'') <> '' Then ']' Else '' End)  As MaterialDescr, " & _
                " UnitDs = (Case When ISNULL(gdUnit.Abbrv,'') <> '' Then ISNULL(gdUnit.Abbrv,'') Else ISNULL(gdUnit.MainDescr,'') End), " & _
                " ISNULL(mm.CategoryID,'') As CategoryID, ISNULL(gdCatg.SubDescr,'') As CategoryDescr, " & _
                " POTnA.ReqdQty, POTnA.ProdQty, ISNULL(PoTnA.SubTeamID, '') As SubTeamID, " & _
                " POTnA.StartEstimatedDt, PoTnA.EstimatedDt, POTnA.ActualDt, PoTnA.StartActualDt, " & _
                " "

            '  strSql &= " " & POFxn.GetUserInPOTeamCount("0,1,5,12,17") & " As TeamMode, "
            If CommonFxn.User.ContactType > 0 Then          ' Customer
                strSql &= " MyTeam = (Case Convert(int, POTnA.JointResponsibilityID) When " & CommonFxn.User.ContactType & " Then 1 Else 0 End), "
            Else
                strSql &= " ISNULL((Select Count(*) from SubTeamDtl " & _
                    " Where SubTeamDtl.UserID = '" & CommonFxn.User.ID & "' And SubTeamDtl.SubTeamhdrID = POTnA.SubTeamID),0) As MyTeam, "
            End If

            strSql &= " (Select Max(POItemDtl.EndDt) From POItemDtl Where POItemDtl.POItemHdrID = POItemHdr.pRowID) As MinConfirmDelDt " & _
                " From POTnA " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader co on co.pRowID = POHdr.CompanyID " & _
                " Left Join ItemMst itmSet on itmSet.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                " Left Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = itm.TnAID " & _
                " Left join GenMst gdClr On gdClr.pGenRowID = POItemDtl.ColorID And gdClr.GenID = '010' " & _
                " Left join GenMst gdAct On gdAct.pGenRowID = POTnA.ActivityID And gdAct.GenID = '045' " & _
                " " & _
                " Left Join sysData22 sys on sys.GenID = '03' And sys.MainID = POTnA.ItemType " & _
                " Left Join vwMaterialMst mm On mm.pRowID = POTnA.MaterialID " & _
                " Left join GenMst gdCatg on gdCatg.GenID='140' And gdCatg.pGenRowID = mm.CategoryID " & _
                " Left Join GenMst gdUnit on gdUnit.pGenRowID = mm.PurchUnitID " & _
                " Where POTnA.pRowID = '" & strPOTnARowID & "' "
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            '------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            dtItemHdr = Dataset.Tables(0)

            If dtItemHdr.Rows.Count < 1 Then Return False
            IsProcrement = Val(dtItemHdr.Rows(0).Item("ItemType")) > 1 And Val(dtItemHdr.Rows(0).Item("ItemType")) <= 11 _
                 And Val(dtItemHdr.Rows(0).Item("ActivityType")) = 4
            ' ==============================================================================================

            ' ============== Initialize Variables ==========================================================
            ' ----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtItemHdr.Rows(0).Item("POType")
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            blnShowRate = Val(strPOTypeID) > 10
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0
            ' ------------------------------------------------------------------

            ' ----- Set Mode ---------------------------------------------------
            intMode = 0
            If Val(dtItemHdr.Rows(0).Item("MyTeam")) > 0 _
                    And InStr("__00__02__", "_" & Format(CommonFxn.User.ContactType, "00") & "_") > 0 _
                    And IsDBNull(dtItemHdr.Rows(0).Item("ActualDt")) _
                    And Val(dtItemHdr.Rows(0).Item("ItemStatus")) < 20 _
                    And Val(dtItemHdr.Rows(0).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0) Then
                intMode = 2
            End If
            ' ------------------------------------------------------------------

            ' ----- Parse PO Type ----------------------------------------------
            blnCanAdd = intMode > 0 And CommonFxn.GetOption(IIf(Val(strPOTypeID) < 50, "301016", "302016") & "051")
            blnCanEdit = intMode > 0 And CommonFxn.GetOption(IIf(Val(strPOTypeID) < 50, "301016", "302016") & "052")
            blnCanDelete = intMode > 0 And CommonFxn.GetOption(IIf(Val(strPOTypeID) < 50, "301016", "302016") & "057")
            intMode = IIf(blnCanAdd Or blnCanEdit, 2, 0)

            Dim strFileName, strFilePath As String
            strFileName = Trim(dtItemHdr.Rows(0).Item("ImageName"))
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
             & "Images\" & strFileName
            If Trim(strFileName) <> "" And UCase(Dir(strFilePath)) = UCase(strFileName) Then
                strImageFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                 & "Images/" & strFileName
            End If

            If Trim(strImageFileName) <> "" AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then : blnShowImage = True
            Else : blnShowImage = False
            End If

            ' ------------------------------------------------------------------
            ' ==============================================================================================

            ' ============== Load Details ==================================================================
            '-------- Load PO Sizes ------------------------------------------
            strSql = " Select ISNULL(POTnA.pRowID,'') As POTnARowID, ISNULL(POItemDtlSizeDtl.ItemSizeID,'') As ItemSizeID, ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As SizeDescr, ISNULL(GenSizeGroupMst.SeqNo,0) As SizeSeqNo, " & _
                " SUM(POItemDtl.QtySet * ISNULL(POItemHdrSizeDtl.OrderQty,POItemHdr.Qty)) As ItemQty, Convert(money,0) As ProdQty " & _
                " From POTnA " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Left join POItemHdrSizeDtl On POItemHdrSizeDtl.POItemHdrID = POItemHdr.pRowID " & If(IsProcrement, "AND 1=2", "") & " " & _
                " " & _
                " Left join POItemDtlSizeDtl On POItemDtlSizeDtl.POItemHdrID = POItemDtl.POItemHdrID And POItemDtlSizeDtl.POItemDtlID = POItemDtl.pRowID " & _
                " 	    And ISNULL(POItemDtlSizeDtl.SetSizeID,'') = ISNULL(POItemHdrSizeDtl.SizeID,'') " & _
                " Left join GenSizeGroupMst On GenSizeGroupMst.pRowID = POItemDtlSizeDtl.ItemSizeID " & _
                " Where POTnA.pRowID = '" & strPOTnARowID & "' " & _
                " Group by ISNULL(POTnA.pRowID,''), ISNULL(POItemDtlSizeDtl.ItemSizeID,''), ISNULL(GenSizeGroupMst.SizeGroupDescr,''), ISNULL(GenSizeGroupMst.SeqNo,0) " & _
                " Order By SizeSeqNo, SizeDescr "
            '------------------------------------------------------------------

            '-------- Load Prodcution Log ------------------------------------
            strSql &= "             " & Chr(253) & "                " & _
                " Select ProdFeed.pRowID, ISNULL(ProdFeed.SizeID,'') As SizeID, " & _
                " ProdFeed.ProdQty, ProdFeed.ProdRate, ProdFeed.ProdRemarks, " & _
                " ProdFeed.ProductionDt, ISNULL(DatePart(d,ProdFeed.ProductionDt) + (DatePart(m,ProdFeed.ProductionDt)*100) + (DatePart(yy,ProdFeed.ProductionDt)*1000),0) As intProductionDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ProdFeed.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ProdFeed.recDt) recDt, " & _
                " ISNULL(um.UserName,'') As recUserName " & _
                " " & _
                " From ProductionFeedback ProdFeed " & _
                " Left Join UserMaster um On um.pUserID = ProdFeed.recUser " & _
                " Where ProdFeed.POTnAID = '" & strPOTnARowID & "' " & _
                " Order by ProdFeed.ProductionDt, ISNULL(ProdFeed.SizeID,'') "
            '------------------------------------------------------------------ 
            Dataset = CommonFxn.GetData(strSql)
            dtItemSize = Dataset.Tables(0)
            dtProdLog = Dataset.Tables(1)
            ' ==============================================================================================

            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayPOItemHeader()
            Dim intRowspan As Integer
            ' ======= PO & Set Details =============================================================================
            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")

            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td colspan='" & IIf(blnShowImage, "9", "5") & "'>&nbsp;" & IIf(IsProcrement, "Procurement", "Production") & " Feedback&nbsp;</td>")
            Response.Write("<td align='right'>")
            Response.Write("<INPUT id='btnClose' class='InputTopButton' onclick='javascript:Close()' type='button' value='Exit' name='btnClose'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Customer, Buyer PO No. & Date --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Customer", "Company") & "&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
            If blnShowCustomer Then
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("CustomerName") & "</a>")
            Else
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("CompanyName") & "</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " No.&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
            Response.Write("" & dtItemHdr.Rows(0).Item("BuyerPONo") & "")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31~16", "76~21~16"))) & " Date&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("BuyerPODt")) & "")
            Response.Write("&nbsp;</td>")

            If blnShowImage Then
                intRowspan = 5
                If dtItemHdr.Rows(0).Item("ItemID") <> Trim(dtItemHdr.Rows(0).Item("SetItemID")) Then intRowspan += 1
                If IsProcrement Then intRowspan += 1
                Response.Write("<td rowspan='" & intRowspan & "' colspan='4' width='25%' align='center' valign='center' class='BorderRight'>")
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                       & "Images\" & Trim(dtItemHdr.Rows(0).Item("ImageName"))
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                       "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                       "&Width=180&Height=150"
                Response.Write("<img border='0' alt='' name='sketch' src='" & strValue & "' onclick='window.open(" & Chr(34) & strImageFileName & Chr(34) & ")' style='cursor:pointer'>")
            Else : Response.Write("&nbsp;")
            End If

            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Vendor, PO No. & Receipt Date --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            If blnShowVendor Then
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("VendorName") & "</a>")
            Else
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questext2'>" & dtItemHdr.Rows(0).Item("CompanyName") & "</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21"))) & "&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("POID") & Chr(34) & ")' class='questext2'>")
            Response.Write("" & Trim(dtItemHdr.Rows(0).Item("IIPONo")) & "</a>")
            If dtItemHdr.Rows(0).Item("OrderType") > 0 Then Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtItemHdr.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & IIf((Not IsPOApprovalEnabled And dtItemHdr.Rows(0).Item("Status") > 0) Or (IsPOApprovalEnabled And dtItemHdr.Rows(0).Item("Status") < 70), " /", "") & "</sup></span>")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtItemHdr.Rows(0).Item("Status") = 65, "Closed", IIf(dtItemHdr.Rows(0).Item("Status") = 50, "Cancel", IIf(dtItemHdr.Rows(0).Item("Status") = 70, "Approved", IIf(dtItemHdr.Rows(0).Item("Status") = 20, "On Hold", IIf(IsPOApprovalEnabled, "Pending", ""))))) & "</sup></span>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Receipt Date", "Issue Date") & "&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ReciptDate")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Set Description & Set Qty ------------------------------------------------
            If dtItemHdr.Rows(0).Item("ItemID") <> Trim(dtItemHdr.Rows(0).Item("SetItemID")) Then
                Response.Write("<tr>")
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Set Description&nbsp;</td>")
                Response.Write("<td width='78%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("POItemHdrRowID") & Chr(34) & ")' class='questions'>")
                If Trim(dtItemHdr.Rows(0).Item("SetItemID")) = "" Then
                    Response.Write(dtItemHdr.Rows(0).Item("ItemSet"))
                Else
                    Response.Write(FrontObject.removeZeros(dtItemHdr.Rows(0).Item("SetItemNo"), 2))
                End If
                If Trim(dtItemHdr.Rows(0).Item("SetColorDescr")) <> "" Then Response.Write(" (" & Trim(dtItemHdr.Rows(0).Item("SetColorDescr")) & ")")
                Response.Write("</a>&nbsp;</td>")

                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Quantity&nbsp;</td>")
                Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                Response.Write("" & Format(dtItemHdr.Rows(0).Item("SetQty"), "##,##0") & "")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------------------------

            ' -- Item Description & Qty ---------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Item Description&nbsp;</td>")
            Response.Write("<td width='68%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("ItemID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("ItemDescr") & "</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Code&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("ItemID") & Chr(34) & ")' class='AncHomePage'>")
            Response.Write(FrontObject.removeZeros(dtItemHdr.Rows(0).Item("ItemNo"), 2))
            If Trim(dtItemHdr.Rows(0).Item("ColorDescr")) <> "" Then Response.Write(" (" & Trim(dtItemHdr.Rows(0).Item("ColorDescr")) & ")")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtItemHdr.Rows(0).Item("ItemStatus") = 65, "Closed", IIf(dtItemHdr.Rows(0).Item("ItemStatus") = 50, "Cancel", IIf(dtItemHdr.Rows(0).Item("ItemStatus") = 20, "On Hold", ""))) & "</sup></span>")
            Response.Write("</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Production Route & TnA End Date ------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Production Route&nbsp;</td>")
            Response.Write("<td width='68%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("TnAID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("TnADescr") & "</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;TnA End Date&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("EndDt")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Activity, Item Qty, & Target Date ----------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Activity&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>" & dtItemHdr.Rows(0).Item("ActivityDescr") & "&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Item Quantity&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>")
            Response.Write("" & Format(dtItemHdr.Rows(0).Item("ItemQty"), "##,##0") & "")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Target Date&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom ErrorMessage Bold'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("EstimatedDt")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Material, Required Qty, & _______ ----------------------------------------
            If IsProcrement Then
                Response.Write("<tr>")
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>")
                Response.Write("&nbsp;" & IIf(Trim(dtItemHdr.Rows(0).Item("CategoryDescr")) <> "", dtItemHdr.Rows(0).Item("CategoryDescr"), dtItemHdr.Rows(0).Item("ItemTypeDescr")) & "&nbsp;")
                Response.Write("</td>")
                Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>" & dtItemHdr.Rows(0).Item("MaterialDescr") & "&nbsp;</td>")

                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Required Qty&nbsp;</td>")
                Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>")
                Response.Write("" & Format(dtItemHdr.Rows(0).Item("ReqdQty"), "##,##0") & "&nbsp;" & Trim(dtItemHdr.Rows(0).Item("UnitDs")) & "")
                Response.Write("&nbsp;</td>")

                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
                Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom Bold'>&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------------------------

            Response.Write("<tr><td colspan='" & IIf(blnShowImage, "10", "6") & "' class='FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            ' ======================================================================================================
        End Sub
        Public Sub DisplayProductionLog()
            If IsNothing(dtProdLog) Then Exit Sub
            If dtProdLog.Rows.Count < 1 Then Exit Sub
            If intFormMode > 0 Then Exit Sub

            Dim intRowLoop, intColLoop, intSrNo, intProductionDt As Integer
            Dim dblProdQty As Double
            Dim drSz() As DataRow

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            ' ============= Put Column Heading =============================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='" & (5 + IIf(blnShowRate, 1, 0) + IIf(dtItemSize.Rows.Count > 1, dtItemSize.Rows.Count, 1)) & "' align='left' valign='middle' class='silver SmallCaps Bold BorderLeftSilver BorderRightSilver BorderTopSilver'>" & IIf(IsProcrement, "Procurement", "Production") & " Log for " & dtItemHdr.Rows(0).Item("ActivityDescr") & "</td>")
            Response.Write("</tr>")

            ' Row 1
            Response.Write("<tr>")
            Response.Write("<td width='1%' rowspan='" & IIf(dtItemSize.Rows.Count > 1, "2", "") & "' nowrap align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver XXSmall Bold'>Sr.<br />No.</td>")
            Response.Write("<td width='4%' rowspan='" & IIf(dtItemSize.Rows.Count > 1, "2", "") & "' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver XXSmall Bold'>" & IIf(IsProcrement, "Receipt", "Production") & "<br />Date</td>")
            Response.Write("<td colspan='" & IIf(dtItemSize.Rows.Count > 1, dtItemSize.Rows.Count, "1") & "' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver XXSmall Bold'>" & IIf(dtItemSize.Rows.Count > 1 Or Trim(dtItemSize.Rows(0).Item("SizeDescr")) = "", "Qty " & IIf(IsProcrement, "Received", "Produced") & "", Trim(dtItemSize.Rows(0).Item("SizeDescr"))) & "</td>")
            If blnShowRate Then Response.Write("<td width='5%' rowspan='" & IIf(dtItemSize.Rows.Count > 1, "2", "") & "' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver XXSmall Bold'>Rate</td>")
            Response.Write("<td rowspan='" & IIf(dtItemSize.Rows.Count > 1, "2", "") & "' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver XXSmall Bold'>Remarks</td>")
            Response.Write("<td width='6%' rowspan='" & IIf(dtItemSize.Rows.Count > 1, "2", "") & "' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver XXSmall Bold'>Updated<br />by</td>")
            Response.Write("<td width='4%' rowspan='" & IIf(dtItemSize.Rows.Count > 1, "2", "") & "' nowrap align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver XXSmall Bold'>Updated<br />on</td>")
            Response.Write("</tr>")

            ' Row 2
            If dtItemSize.Rows.Count > 1 Then
                Response.Write("<tr>")
                For intColLoop = 0 To dtItemSize.Rows.Count - 1
                    Response.Write("<td width='4%' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite XXSmall Bold'>")
                    Response.Write("" & Trim(dtItemSize.Rows(intColLoop).Item("SizeDescr")) & "")
                    Response.Write("<br />" & Format(dtItemSize.Rows(intColLoop).Item("ItemQty"), "##,##0") & "")
                    Response.Write("</td>")
                Next
                Response.Write("</tr>")
            End If
            ' ==============================================================================================

            ' ============= Put Details ====================================================================
            intRowLoop = 0 : intSrNo = 1
            While intRowLoop < dtProdLog.Rows.Count
                intProductionDt = dtProdLog.Rows(intRowLoop).Item("intProductionDt")

                ' -- Format Row ---------------------------------------
                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td width='1%' nowrap align='right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>")
                Response.Write("" & Format(intSrNo, "0") & ".&nbsp;")
                Response.Write("</td>")

                ' Prod Date
                Response.Write("<td width='4%' nowrap align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtProdLog.Rows(intRowLoop).Item("ProductionDt")) & "&nbsp;")
                Response.Write("</td>")

                ' Qty
                For intColLoop = 0 To dtItemSize.Rows.Count - 1
                    drSz = dtProdLog.Select("intProductionDt = " & intProductionDt & " And SizeID = '" & Trim(dtItemSize.Rows(intColLoop).Item("ItemSizeID")) & "'")
                    dblProdQty = 0
                    If drSz.Length > 0 Then dblProdQty = drSz(0).Item("ProdQty")
                    dtItemSize.Rows(intColLoop).Item("ProdQty") += dblProdQty

                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("" & Format(dblProdQty, "##,##0.##") & "&nbsp;")
                    Response.Write("</td>")
                Next

                If blnShowRate Then ' Rate
                    Response.Write("<td width='5%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("" & Format(dtProdLog.Rows(intRowLoop).Item("ProdRate"), "##,##0.00") & "&nbsp;")
                    Response.Write("</td>")
                End If

                ' Remarks
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("" & Replace(Replace(dtProdLog.Rows(intRowLoop).Item("ProdRemarks"), Chr(10), ""), Chr(13), "<br />") & "&nbsp;")
                Response.Write("</td>")

                ' Updated by
                Response.Write("<td width='6%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("" & Trim(dtProdLog.Rows(intRowLoop).Item("recUserName")) & "&nbsp;")
                Response.Write("&nbsp;</td>")

                ' Updated on
                Response.Write("<td width='4%' nowrap align='left' valign='top' class='BorderRightSilver BorderTop questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtProdLog.Rows(intRowLoop).Item("recDt")) & "&nbsp;")
                Response.Write("</td>")

                Response.Write("</tr>")
                ' -----------------------------------------------------

                ' -- Skip ProdLog for same Date -----------------------
                Do While intRowLoop < dtProdLog.Rows.Count
                    If dtProdLog.Rows(intRowLoop).Item("intProductionDt") <> intProductionDt Then Exit Do
                    intRowLoop += 1
                Loop
                ' -----------------------------------------------------

                intSrNo += 1
            End While
            ' ==============================================================================================

            ' ============= Put Total ======================================================================
            If dtProdLog.Rows.Count > 1 Then
                Response.Write("<tr>")
                Response.Write("<td width='5%' colspan='2' nowrap align='right' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver XXSmall Bold'>&nbsp;" & IIf(IsProcrement, "Received", "Produced") & "-T-D&nbsp;</td>")

                For intColLoop = 0 To dtItemSize.Rows.Count - 1
                    Response.Write("<td width='4%' nowrap align='right' valign='middle' class='silver BorderRightWhite BorderTopSilver XXSmall Bold'>")
                    Response.Write("" & Format(dtItemSize.Rows(intColLoop).Item("ProdQty"), "##,##0") & "")
                    Response.Write("</td>")
                Next

                If blnShowRate Then Response.Write("<td width='5%' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver XXSmall Bold'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver XXSmall Bold'>&nbsp;</td>")
                Response.Write("<td width='10%' colspan='2' nowrap align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver XXSmall Bold'>&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' ==============================================================================================
            Response.Write("<tr><td colspan='" & (6 + IIf(dtItemSize.Rows.Count > 1, dtItemSize.Rows.Count, 1)) & "' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")

            ' ============= Put Buttons ====================================================================
            If intMode > 0 And (blnCanAdd Or blnCanEdit Or blnCanDelete) Then
                Response.Write("<tr class='yellow'><td colspan='" & (5 + IIf(blnShowRate, 1, 0) + IIf(dtItemSize.Rows.Count > 1, dtItemSize.Rows.Count, 1)) & "' align='center' valign='middle'>")
                If blnCanAdd Then
                    Response.Write("<a href='javascript:ChangeFormMode(1)'" & " class='AncHomePage'>Add " & IIf(IsProcrement, "Procurement", "Production") & " Feedback</a>")
                End If
                If blnCanEdit Then
                    If blnCanAdd Then Response.Write("<span class='questext2 Bold'>&nbsp;&nbsp;|&nbsp;&nbsp;</span>")
                    Response.Write("<a href='javascript:ChangeFormMode(2)'" & " class='AncHomePage'>Edit Last " & IIf(IsProcrement, "Procurement", "Production") & " Feedback</a>")
                End If
                If blnCanDelete Then
                    If blnCanAdd Or blnCanEdit Then Response.Write("<span class='questext2 Bold'>&nbsp;&nbsp;|&nbsp;&nbsp;</span>")
                    Response.Write("<a href='javascript:ChangeFormMode(7)'" & " class='AncHomePage'>Delete Last " & IIf(IsProcrement, "Procurement", "Production") & " Feedback</a>")
                End If
                Response.Write("</td></tr>")
            End If
            ' ==============================================================================================

            Response.Write("</table>")

        End Sub
        Public Sub DisplayProductionFeedbackEntry()
            If intMode <= 0 Or intFormMode <= 0 Or intFormMode > 5 Then Exit Sub

            Dim intSzLoop, intLastRecord, intProdDate As Integer
            Dim dblProdQty, dblProdQtyTD, dblToProdQty As Object
            Dim strValue, strValue2, strProdDtlRowID As String
            Dim drSz() As DataRow

            If intFormMode <> 1 And IsNothing(dtProdLog) Then intFormMode = 1
            If intFormMode <> 1 And dtProdLog.Rows.Count < 1 Then intFormMode = 1
            If intFormMode <> 1 Then intLastRecord = dtProdLog.Rows.Count - 1

            intProdDate = 0
            If intFormMode = 2 Then intProdDate = dtProdLog.Rows(intLastRecord).Item("intProductionDt")

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            ' ============= Heading ========================================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='6' align='left' valign='middle' class='silver SmallCaps Bold BorderLeftSilver BorderRightSilver BorderTopSilver'>" & IIf(IsProcrement, "Procurement", "Production") & " Feedback for " & dtItemHdr.Rows(0).Item("ActivityDescr") & "</td>")
            Response.Write("</tr>")
            ' ==============================================================================================

            ' ============= Date, Rate, Task Completed =====================================================
            Response.Write("<tr>")
            ' Production Date
            strValue = "" : strValue2 = ""
            If intFormMode = 2 Then
                strValue = CommonFxn.DateCheck.DateToString(dtProdLog.Rows(intLastRecord).Item("ProductionDt"))
            Else
                strValue = CommonFxn.DateCheck.DateToString(Now())
            End If

            dblProdQtyTD = dtProdLog.Compute("Max(ProductionDt)", "intProductionDt <> " & intProdDate & "")
            If Not IsDBNull(dblProdQtyTD) Then strValue2 = CommonFxn.DateCheck.DateToString(dblProdQtyTD)

            Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;Date&nbsp;</td>")
            Response.Write("<td nowrap width='2%' colspan='" & IIf(blnShowRate, "1", "3") & "' align='left' valign='middle' class='BorderRight BorderTop'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtProductionDt", "hdProductionDt", strValue))
            Response.Write("<input type='hidden' id='hdLastProductionDt' name='hdLastProductionDt' value='" & strValue2 & "' />")
            Response.Write("</td>")

            ' Production Rate
            If blnShowRate Then
                strValue = "0.00"
                If intFormMode = 2 Then strValue = Format(dtProdLog.Rows(intLastRecord).Item("ProdRate"), "0.00")
                Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Rate&nbsp;</td>")
                Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
                Response.Write("<input type='text' id='txtProdRate' name='txtProdRate' value='" & strValue & "' onblur='checkNumeric(this, 0)' class='InputBorder questext2' style='width:70px; text-align: right' TabIndex='2' />")
                Response.Write("&nbsp;</td>")
            End If

            ' Production Complete
            Response.Write("<td nowrap colspan='2' width='30%' align='left' valign='middle' class='BorderRightSilver BorderTop'>")
            Response.Write("&nbsp;<input type='checkbox' name='chkTaskDone' id='chkTaskDone' value='1' TabIndex='7' />")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkTaskDone)'>Activity Completed</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ==============================================================================================

            ' ============= Qty Produced ===================================================================
            If dtItemSize.Rows.Count > 1 Then

                ' -- Put Size Column Heading --------------------------
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' rowspan='" & (dtItemSize.Rows.Count + 1) & "' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;Qty&nbsp;</td>")
                Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRight BorderTop yellow NinePX Bold'>&nbsp;Size&nbsp;</td>")
                Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRight BorderTop yellow NinePX Bold'>&nbsp;To " & IIf(IsProcrement, "Receive", "Produce") & "&nbsp;</td>")
                Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRight BorderTop yellow NinePX Bold'>&nbsp;" & IIf(IsProcrement, "Received", "Produced") & "-T-D&nbsp;</td>")
                Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRight BorderTop yellow NinePX Bold'>&nbsp;Qty&nbsp;</td>")
                Response.Write("<td nowrap align='center' rowspan='" & (dtItemSize.Rows.Count + 1) & "' valign='middle' class='BorderRightSilver BorderTop NinePX Bold'>&nbsp;</td>")
                Response.Write("</tr>")
                ' -----------------------------------------------------

                ' -- Put Size Rows ------------------------------------
                For intSzLoop = 0 To dtItemSize.Rows.Count - 1

                    dblToProdQty = dtItemSize.Rows(intSzLoop).Item("ItemQty")
                    dblProdQtyTD = dtProdLog.Compute("Sum(ProdQty)", "intProductionDt <> " & intProdDate & " And SizeID = '" & Trim(dtItemSize.Rows(intSzLoop).Item("ItemSizeID")) & "' ")
                    If IsDBNull(dblProdQtyTD) Then dblProdQtyTD = 0

                    dblProdQty = 0 : strProdDtlRowID = ""
                    drSz = dtProdLog.Select("intProductionDt = " & intProdDate & " And SizeID = '" & Trim(dtItemSize.Rows(intSzLoop).Item("ItemSizeID")) & "' ")
                    If drSz.Length > 0 Then
                        dblProdQty = drSz(0).Item("ProdQty") : strProdDtlRowID = drSz(0).Item("pRowID")
                    End If

                    Response.Write("<tr>")
                    ' Size
                    Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                    Response.Write("" & Trim(dtItemSize.Rows(intSzLoop).Item("SizeDescr")) & "&nbsp;")
                    Response.Write("<input type='hidden' id='hdProdSizeID' name='hdProdSizeID' value='" & Trim(dtItemSize.Rows(intSzLoop).Item("ItemSizeID")) & "' />")
                    Response.Write("</td>")

                    ' Order Qty
                    Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type='text' id='txtToProdQty' name='txtToProdQty' value='" & Format(dblToProdQty, "0.##") & "' readOnly class='InputNoBorder questext2' style='width:70px; text-align: right' TabIndex='72' />")
                    Response.Write("</td>")

                    ' Produced-T-D
                    Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRight BorderTop yquestext2'>")
                    Response.Write("<input type='text' id='txtProdQtyTD' name='txtProdQtyTD' value='" & Format(dblProdQtyTD, "0.##") & "' readOnly class='InputNoBorder questext2' style='width:70px; text-align: right' TabIndex='72' />")
                    Response.Write("</td>")

                    ' Qty
                    Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type='text' id='txtProdQty' name='txtProdQty' value='" & Format(dblProdQty, "0.##") & "' onblur='CheckProdQty(" & intSzLoop & ")' class='InputBorder questext2' style='width:70px; text-align: right; " & IIf(dblProdQty + dblProdQtyTD > dblToProdQty, "border-color:red", "") & "' TabIndex='11' />")
                    Response.Write("<input id='hdRowID' name='hdRowID' type='hidden' value='" & strProdDtlRowID & "'>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                Next
                ' -----------------------------------------------------
            Else

                dblToProdQty = IIf(IsProcrement, dtItemHdr.Rows(0).Item("ReqdQty"), dtItemHdr.Rows(0).Item("ItemQty"))
                dblProdQtyTD = dtProdLog.Compute("Sum(ProdQty)", "intProductionDt <> " & intProdDate)
                If IsDBNull(dblProdQtyTD) Then dblProdQtyTD = 0
                dblProdQty = 0 : strProdDtlRowID = ""
                drSz = dtProdLog.Select("intProductionDt = " & intProdDate & "")
                If drSz.Length > 0 Then
                    dblProdQty = drSz(0).Item("ProdQty") : strProdDtlRowID = drSz(0).Item("pRowID")
                End If

                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & IIf(IsProcrement, "Received", "Produced") & "-T-D&nbsp;</td>")
                Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' id='txtProdQtyTD' name='txtProdQtyTD' value='" & Format(dblProdQtyTD, "0.##") & "' readOnly class='InputNoBorder questext2' style='width:70px; text-align: right' TabIndex='72' />")
                Response.Write("<input type='text' id='txtToProdQty' name='txtToProdQty' value='" & Format(dblToProdQty, "0.##") & "' readOnly class='InputNoBorder questext2' style='width:0px; height:0px; visibility:hidden' TabIndex='72' />")
                Response.Write("&nbsp;</td>")


                Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Qty&nbsp;</td>")
                Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderRight BorderTop'>")
                Response.Write("<input type='text' id='txtProdQty' name='txtProdQty' value='" & Format(dblProdQty, "0.##") & "' onblur='CheckProdQty(" & intSzLoop & ")' class='InputBorder questext2' style='width:70px; text-align: right; " & IIf(dblProdQty + dblProdQtyTD > dblToProdQty, "border-color:red", "") & "' TabIndex='11' />")
                Response.Write("<input id='hdRowID' name='hdRowID' type='hidden' value='" & strProdDtlRowID & "'>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td nowrap colspan='2' width='30%' align='left' valign='middle' class='BorderRightSilver BorderTop questext2 Bold'>&nbsp;")
                If Trim(dtItemSize.Rows(0).Item("SizeDescr")) <> "" Then Response.Write("Size: " & Trim(dtItemSize.Rows(0).Item("SizeDescr")) & "") '' Not IsNothing(dtItemSize) AndAlso dtItemSize.Rows.Count > 0 AndAlso 
                Response.Write("<input type='hidden' id='hdProdSizeID' name='hdProdSizeID' value='" & Trim(dtItemSize.Rows(intSzLoop).Item("ItemSizeID")) & "' />")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' ==============================================================================================

            ' ============= Remarks ========================================================================
            Response.Write("<tr>")
            strValue = ""
            If intFormMode = 2 Then strValue = Replace(Replace(Trim(dtProdLog.Rows(intLastRecord).Item("ProdRemarks")), Chr(10), ""), Chr(13), "<br />")
            Response.Write("<td nowrap width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;Remarks&nbsp;</td>")
            Response.Write("<td nowrap width='98%' colspan='5' align='left' valign='middle' class='BorderRightSilver BorderTop'>")
            Response.Write("<textarea id='txtProdRemarks' name='txtProdRemarks' TabIndex='21' rows='3' class='inputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)'>" & strValue & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ==============================================================================================

            Response.Write("<tr><td colspan='6' align='center' valign='middle' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")

            ' ============= Put Buttons ====================================================================
            Response.Write("<tr><td colspan='6' align='center' valign='middle'>")
            Response.Write("<input type='button' id='btnSaveMe' name='btnSaveMe' value='Save' onclick='ChangeFormMode(5)' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px; margin-right: 4px' tabindex ='28' />")
            Response.Write("<input type='button' id='btnCancelMe' name='btnCancelMe' " & IIf(dtProdLog.Rows.Count < 1, " value='Exit' onclick='Close()' ", " value='Cancel' onclick='ChangeFormMode(0)' ") & "' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px' tabindex ='29' />")
            Response.Write("</td></tr>")
            Response.Write("</table>")
            ' ==============================================================================================

        End Sub
#End Region

#Region " Save Data - Production FeedBack "
        Protected Sub btnPageReload_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageReload.ServerClick
            If intFormMode = 7 Then
                DeleteProductionDetail()
            ElseIf intFormMode = 5 Then
                SaveProductionDetail()
            End If
        End Sub
        Public Function SaveProductionDetail() As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewDtlID, strProdDt, strProdDtlRowID(), strProdSizeID(), strProdQty(), strRemarks As String
            Dim dblProdRate As Double

            ' -- Get Form Values ----------------------------------
            strProdDtlRowID = Request.Form.GetValues("hdRowID")
            strProdSizeID = Request.Form.GetValues("hdProdSizeID")
            strProdQty = Request.Form.GetValues("txtProdQty")
            strProdDt = Trim(Request("txtProductionDt"))
            dblProdRate = Val(Request("txtProdRate"))
            strRemarks = Trim(Request("txtProdRemarks"))
            ' -----------------------------------------------------

            ' -- Server side Validation ---------------------------
            '   - None -
            ' -----------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Return False
            End If

            ' -- Save Production Feedback -------------------------
            For intLoop = 0 To strProdQty.Length - 1
                If Trim(strProdDtlRowID(intLoop)) = "" Then         ' Insert
                    If Val(strProdQty(intLoop)) > 0 Then
                        strNewDtlID = CommonFxn.GenerateNewID("ProductionFeedback")
                        strQry = " Insert into ProductionFeedback (pRowID, LocID, POTnAID, " & _
                            " ProductionDt, SizeID, ProdQty, ProdRate, ProdRemarks, " & _
                            " recDirty, recEnable, recUser, recDt, recAddDt) " & _
                            " values( '" & strNewDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strPOTnARowID & "', " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(strProdDt) & ", " & _
                            " " & IIf(Trim(strProdSizeID(intLoop)) = "", "null", "'" & Trim(strProdSizeID(intLoop)) & "'") & ", " & _
                            " " & Val(strProdQty(intLoop)) & ", " & Val(dblProdRate) & ", " & _
                            " '" & Replace(Trim(strRemarks), "'", "''") & "', " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', getdate(), getdate() )"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not Insert Production Feedback!!")
                            Return False
                        End If
                    End If
                Else
                    If Val(strProdQty(intLoop)) > 0 Then            ' Update
                        strQry = " Update ProductionFeedback set " & _
                            " ProductionDt = " & CommonFxn.DateCheck.GetStr2DateToSave(strProdDt) & ", " & _
                            " SizeID = " & IIf(Trim(strProdSizeID(intLoop)) = "", "null", "'" & Trim(strProdSizeID(intLoop)) & "'") & ", " & _
                            " ProdQty = " & Val(strProdQty(intLoop)) & ", ProdRate = " & Val(dblProdRate) & ", " & _
                            " ProdRemarks = '" & Replace(Trim(strRemarks), "'", "''") & "', " & _
                            " recDirty=1, recEnable=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                            " Where pRowID = '" & Trim(strProdDtlRowID(intLoop)) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not Update Production Feedback!!")
                            Return False
                        End If
                    Else                                            ' Delete
                        strQry = " Delete ProductionFeedback " & _
                            " Where pRowID = '" & Trim(strProdDtlRowID(intLoop)) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not Delete Production Feedback!!")
                            Return False
                        End If
                    End If
                End If
            Next
            ' -----------------------------------------------------

            ' -- Update PO TnA ------------------------------------
            If Not POFxn.UpdatePOTnAProductionDates(strPOTnARowID, Val(Request("chkTaskDone")) > 0) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update PO TnA Details!!")
                Return False
            End If
            POFxn.UpdatePOItemProductionQty(dtItemHdr.Rows(0).Item("POItemDtlRowID"))
            ' -----------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            ErrorCode2Msg("")
            LoadData()
            intFormMode = 0
            intRefreshParent = 1
            If dtProdLog.Rows.Count < 1 Then intCloseMe = 1
            Return True
        End Function
        Private Function DeleteProductionDetail() As Boolean
            Dim strQry As String
            Dim intLoop As Integer
            Dim drProgLog() As DataRow

            ' -- Get Production Feedback Row ID -------------------
            If IsNothing(dtProdLog) Then Return False
            If dtProdLog.Rows.Count < 1 Then Return False
            drProgLog = dtProdLog.Select("intProductionDt = " & dtProdLog.Rows(dtProdLog.Rows.Count - 1).Item("intProductionDt") & "")
            ' -----------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to the database!")
                Return False
            End If
            ' -- Delete Record ------------------------------------
            For intLoop = 0 To drProgLog.Length - 1
                strQry = " Delete ProductionFeedBack Where pRowID = '" & drProgLog(intLoop).Item("pRowID") & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Delete Last Production FeedBack!!")
                    Return False
                End If
            Next
            ' -----------------------------------------------------

            ' -- Update PO TnA ------------------------------------
            If Not POFxn.UpdatePOTnAProductionDates(strPOTnARowID) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update PO TnA Details!!")
                Return False
            End If
            POFxn.UpdatePOItemProductionQty(dtItemHdr.Rows(0).Item("POItemDtlRowID"))
            ' -----------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            intFormMode = 0
            LoadData()
            intRefreshParent = 1
            If dtProdLog.Rows.Count < 1 Then intCloseMe = 1

            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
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
            sbScript.Append(" InitJS('PRODUCTIONFEEDBACK', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region

    End Class

End Namespace
