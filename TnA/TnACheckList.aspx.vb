Namespace BuyerEaseBH

    Partial Class TnACheckList
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtItemHdr, dtActivityCheckkList As New DataTable

        Public strOptionID, strPOTnARowID, strActivityID, strPOTypeID, strPOTypeDescr, strImageFileName, strValue As String
        Public intDtFormat, intMode, IsPOApprovalEnabled As Integer
        Public blnRefresh, blnShowCustomer, blnShowVendor, blnActual, blnShowImage As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(TnACheckList))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strPOTnARowID = Trim(Request("POTnARowID"))
            strActivityID = Trim(Request("ActivityID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg("")
            Me.Title = "Check-List for " & Trim(dtItemHdr.Rows(0).Item("ActivityDescr"))
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Function LoadData() As Boolean
            Dim strSql As String

            ' ============== Load Data =====================================================================
            ' ------ Load PO Details ------------------------------------------------
            strSql = " SELECT POHdr.pRowID As POID, POHdr.POType, " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo," & _
                " POHdr.BuyerPODt, POHdr.IIPONo, POHdr.ReciptDate, " & _
                " POHdr.OrderType, POHdr.Status, POItemHdr.Status As ItemStatus, " & _
                " POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                " POHdr.VendorID, vend.DisplayName As VendorName, ISNULL(POHdr.SeasonID,'') As SeasonID, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(POHdr.QRID,'') As QRID, " & _
                " ISNULL(POHdr.LRID,'') As LRID, ISNULL(POHdr.QPAID,'') As QPAID, " & _
                " " & _
                " POItemHdr.pRowID As POItemHdrRowID, " & _
                " ISNULL(POItemHdr.ItemID,'') As SetItemID, ISNULL(itmSet.ItemNo,'') As SetItemNo, " & _
                " ISNULL(POItemHdr.ColorID,'') As SetColorID, ISNULL(gdHdrClr.MainDescr,'') As SetColorDescr, " & _
                " ISNULL(POItemHdr.ItemSet,'') As ItemSet, POItemHdr.CustomerItemRef, POItemHdr.CustomerItemDescr, " & _
                " POItemHdr.VendorItemRef, POItemHdr.BarCodeCaption+' '+ POItemHdr.UPCNo as UPCNo, ISNULL(POItemHdr.SizeGroupID,'') As SizeGroupID, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                " " & _
                " POItemDtl.pRowID As POItemDtlRowID, POItemDtl.EndDt, " & _
                " ISNULL(POItemDtl.ItemID,'') As ItemID, ISNULL(itm.ItemNo,'') As ItemNo, ISNULL(itm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(itm.ImageName,'') as ImageName, ISNULL(POItemDtl.ColorID,'') As ItemColorID, " & _
                " ISNULL(gdClr.MainDescr,'') As ColorDescr, " & _
                " ISNULL(itm.TnAID,'') As TnAID, ISNULL(TnAMst.ProdRoute,'') As TnADescr, " & _
                " POItemDtl.QtySet As QtySet, (POItemDtl.QtySet * POItemHdr.Qty) As ItemQty, POItemHdr.Qty As SetQty, " & _
                " " & _
                " POTnA.pRowID As POTnARowID, ISNULL(gdAct.numVal3,0) As ActivityType, ISNULL(gdAct.numVal7, 0) As IsCommonActivity, " & _
                " ISNULL(POTnA.ActivityID,'') As ActivityID, ISNULL(gdAct.MainDescr,'') As ActivityDescr, " & _
                " POTnA.ProdQty, ISNULL(PoTnA.SubTeamID, '') As SubTeamID, ISNULL(POTnA.SubTeamMemberID,'') As SubTeamMemberID, " & _
                " POTnA.StartEstimatedDt, PoTnA.EstimatedDt, POTnA.ActualDt, PoTnA.StartActualDt, " & _
                " 0 As IsEstimatedDtDirty, 0 As IsActualDtDirty, 0 As IsSubTeamMemberDirty, 0 As IsAllocateToAll, '' As Remarks, "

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
                " Where POTnA.pRowID = '" & strPOTnARowID & "' "
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            '------------------------------------------------------------------

            '-------- Load Activity Check List -------------------------------
            strSql &= "             " & Chr(253) & "                " & _
                " Select gdChk.pRowID As CheckListID, gdChk.SeqNo, ISNULL(poChk.CheckListDs,gdChk.SizeGroupDescr) As CheckListDescr, " & _
                "       ISNULL(gdChk.chrVal1,'') As PPMGroupID, ISNULL(gdGrp.MainDescr,'[General]') As PPMGroupDs, ISNULL(gdGrp.numVal1,0) As PPMGroupSeq, " & _
                "       ISNULL(gdChk.numVal1,1) As ShowDiscussed, ISNULL(gdChk.numVal2,1) As ShowDiscussedOn, " & _
                "       ISNULL(gdChk.numVal3,1) As ShowDoneOn, " & _
                "       ISNULL(poChk.pRowID,'') As POTnACheckListRowID, pochk.DiscussDt, pochk.DoneDt, ISNULL(poChk.Remarks,'') As Remarks, " & _
                "       ISNULL(poChk.recEnable,1) As recEnable, 0 as recDirty " & _
                " From GenSizeGroupMst gdChk " & _
                " Left Join GenMst gdGrp on gdGrp.pGenRowID = gdChk.chrVal1 " & _
                " Left Join POTnACheckList poChk on poChk.CheckListID = gdChk.pRowID And poChk.POTnAID = '" & strPOTnARowID & "' " & _
                " WHERE gdChk.GenRowID = '" & strActivityID & "' " & _
                " Order by PPMGroupSeq, PPMGroupID, SeqNo, CheckListDescr "
            '------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            dtItemHdr = Dataset.Tables(0)
            dtActivityCheckkList = Dataset.Tables(1)

            If dtItemHdr.Rows.Count < 1 Then Return False
            ' ==============================================================================================

            ' ----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtItemHdr.Rows(0).Item("POType")
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0
            ' ------------------------------------------------------------------

            ' ----- Set Mode ---------------------------------------------------
            intMode = 0
            If Val(dtItemHdr.Rows(0).Item("MyTeam")) > 0 _
                    And InStr("__00__02__", "_" & Format(CommonFxn.User.ContactType, "00") & "_") > 0 _
                    And IsDBNull(dtItemHdr.Rows(0).Item("ActualDt")) _
                        And Val(dtItemHdr.Rows(0).Item("ItemStatus")) <= 20 _
                        And (Val(dtItemHdr.Rows(0).Item("Status")) = 20 Or Val(dtItemHdr.Rows(0).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0)) Then

                intMode = 2
            End If
            ' ------------------------------------------------------------------


            ' -- User Rights ---------------------------------------------------
            blnActual = False
            If Val(dtItemHdr.Rows(0).Item("ItemStatus")) <= 20 _
                    And (Val(dtItemHdr.Rows(0).Item("Status")) = 20 Or Val(dtItemHdr.Rows(0).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0)) Then
                blnActual = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & IIf(UCase(Trim(strActivityID)).StartsWith("SYS"), "014", "012")) AndAlso InStr("__5__6__7__8__", Val(dtItemHdr.Rows(0).Item("Status"))) < 1 AndAlso Val(dtItemHdr.Rows(0).Item("MyTeam")) > 0
            End If
            '--------------------------------------------------------------------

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

            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayPOItemHeader()
            Dim strValue As String
            Dim intRowspan As Integer

            ' ======= PO & Set Details =============================================================================
            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")

            Response.Write("<tr class='GroupHead' height='20'>")
            Response.Write("<td colspan='" & IIf(blnShowImage, "9", "5") & "'>&nbsp;Activity Check-List&nbsp;</td>")
            Response.Write("<td align='right'>")
            strValue = Trim(strActivityID) & "|" & Trim(strPOTnARowID) & "|" & Trim(strPOTypeID)
            Response.Write("<INPUT id='btnPrint' class='InputTopButton' onclick='javascript:jsCallMasterForm(" & Chr(34) & "REPORTVIEWER" & Chr(34) & "," & Chr(34) & "PRINTCL" & Chr(34) & "," & Chr(34) & strValue & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")' type='button' value='Print' name='btnPrint'>&nbsp;&nbsp;&nbsp;&nbsp;")
            '' Response.Write("<INPUT id='btnPrint' class='InputTopButton' onclick='javascript:PrintDocs( " & Chr(34) & "PRINTCL" & Chr(34) & "," & Chr(34) & Trim(strActivityID) & Chr(34) & "," & Chr(34) & Trim(strPOTnARowID) & Chr(34) & ")' type='button' value='Print' name='btnPrint'>&nbsp;&nbsp;&nbsp;&nbsp;")
            Response.Write("<INPUT id='btnClose' class='InputTopButton' onclick='javascript:CloseME()' type='button' value='Exit' name='btnClose'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Customer, Buyer PO No. & Date --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Customer", "Company") & "&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
            If blnShowCustomer Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("CustomerName") & "</a>")
            Else
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("CompanyName") & "</a>")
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
                intRowspan = 6
                If dtItemHdr.Rows(0).Item("ItemID") <> Trim(dtItemHdr.Rows(0).Item("SetItemID")) Then intRowspan += 1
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
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("VendorName") & "</a>")
            Else
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("CompanyName") & "</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21"))) & "&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>")
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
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
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("POItemHdrRowID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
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
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("ItemID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("ItemDescr") & "</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Code&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("ItemID") & Chr(34) & ")' class='AncHomePage'>")
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                Response.Write(Trim(dtItemHdr.Rows(0).Item("ItemNo")))
            Else
                Response.Write(FrontObject.removeZeros(dtItemHdr.Rows(0).Item("ItemNo"), 2))
            End If
            If Trim(dtItemHdr.Rows(0).Item("ColorDescr")) <> "" Then Response.Write(" (" & Trim(dtItemHdr.Rows(0).Item("ColorDescr")) & ")")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtItemHdr.Rows(0).Item("ItemStatus") = 65, "Closed", IIf(dtItemHdr.Rows(0).Item("ItemStatus") = 50, "Cancel", IIf(dtItemHdr.Rows(0).Item("ItemStatus") = 20, "On Hold", ""))) & "</sup></span>")
            Response.Write("</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Production Route & TnA End Date ------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Production Route&nbsp;</td>")
            Response.Write("<td width='68%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "TNA" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("TnAID") & Chr(34) & ")' class='questions'>" & dtItemHdr.Rows(0).Item("TnADescr") & "</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;TnA End Date&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("EndDt")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Activity & Target Date ---------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Activity&nbsp;</td>")
            Response.Write("<td width='68%' colspan='3' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>" & dtItemHdr.Rows(0).Item("ActivityDescr") & "&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Target Date&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom ErrorMessage Bold'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("EstimatedDt")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Inspector & Actual Date --------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Inspector&nbsp;</td>")
            Response.Write("<td width='67%' colspan='2' nowrap align='left' valign='middle' class='BorderBottom questext2'>")
            strValue = Trim(dtItemHdr.Rows(0).Item("SubTeamMemberID"))
            If strValue = "" Then strValue = FrontObject.RetrieveInfo("SubTeamDetail", "SubTeamHdrID='" & Trim(dtItemHdr.Rows(0).Item("QRID")) & "' And UserID ='" & CommonFxn.User.ID & "' ", "pRowID")
            Response.Write(FrontObject.BuildHTMLCombo(FrontObject.FillEnableSubTeamMembers(Trim(dtItemHdr.Rows(0).Item("QRID")), "", "[Not Planned]", Trim(strValue)), "cboSubTeamMember", Trim(strValue), "", 0, True, , , , 0))
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;<input type='checkbox' id='chkAllocateToAll' name='chkAllocateToAll' value='1' /> ")
            Response.Write("</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Completion Date&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom ErrorMessage Bold'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtActualDt", "hdActualDt", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ActualDt")), 0, blnActual, False, , , "JavaScript:jsCheckActual()"))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            Response.Write("<tr><td colspan='" & IIf(blnShowImage, "10", "6") & "' class='FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            ' ======================================================================================================
        End Sub
        Public Sub DisplayTnACheckList()
            If IsNothing(dtActivityCheckkList) Then Exit Sub
            If dtActivityCheckkList.Rows.Count < 1 Then Exit Sub

            Dim intRowLoop, intColCount, intSrNo, intSubSrNo As Integer
            Dim strPPMGroupID, sVal As String
            Dim blnIsDone, blnIsDiscuss, blnShowDiscussed, blnShowDiscussedOn, blnShowDoneOn, _
                blnShowAnyDiscussed, blnShowAnyDiscussedOn, blnShowAnyDoneOn As Boolean


            blnShowAnyDiscussed = dtActivityCheckkList.Select("ShowDiscussed > 0").Length > 0
            blnShowAnyDiscussedOn = dtActivityCheckkList.Select("ShowDiscussed > 0 And ShowDiscussedOn > 0").Length > 0
            blnShowAnyDoneOn = dtActivityCheckkList.Select("ShowDoneOn > 0").Length > 0
            intColCount = 5 + IIf(blnShowAnyDiscussed, 1, 0) + IIf(blnShowAnyDiscussedOn, 1, 0) + IIf(blnShowAnyDoneOn, 1, 0)

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")

            ' ============= Put Column Heading =============================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='" & intColCount & "' align='left' valign='middle' class='silver SmallCaps Bold BorderLeftSilver BorderRightSilver BorderTopSilver'>Check-List for " & dtItemHdr.Rows(0).Item("ActivityDescr") & "</td>")
            Response.Write("</tr>")

            ' Row 1
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' " & IIf(intMode > 0, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver XXSmall Bold'>Sr.<br />No.</td>")
            Response.Write("<td nowrap width='55%' colspan='2' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver XXSmall Bold'>Check-List</td>")
            If blnShowAnyDiscussed Then Response.Write("<td nowrap width='2%' colspan='" & IIf(blnShowAnyDiscussedOn, "2", "1") & "' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver XXSmall Bold'>Discussed</td>")
            Response.Write("<td nowrap width='2%' colspan='" & IIf(blnShowAnyDoneOn, "2", "1") & "' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver XXSmall Bold'>Done</td>")
            Response.Write("<td nowrap width='39%' " & IIf(intMode > 0, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver XXSmall Bold'>Remarks</td>")
            Response.Write("</tr>")

            ' Row 2
            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='55%' colspan='2' align='center' valign='middle' class='silver BorderRightWhite XXSmall Bold'>&nbsp;</td>")

                If blnShowAnyDiscussed Then
                    Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderRightWhite " & IIf(blnShowAnyDiscussedOn, "BorderTopWhite", "") & " XXSmall Bold'>")
                    Response.Write("<input type=checkbox id='chkHDiscussDt' name='chkHDiscussDt' value='1' onclick='javascript:OnChkDatesAll(1)' />")
                    Response.Write("</td>")

                    If blnShowAnyDiscussedOn Then
                        Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite XXSmall Bold'>")
                        Response.Write(FrontObject.GetC1DateTextHTML("txtHDiscussDt", "hdHDiscussDt", "", , , , , , "SetHdrDate(1)"))
                        Response.Write("<input type='hidden' id='hdHDiscussDt2' name='hdHDiscussDt2' value='' />")
                        Response.Write("</td>")
                    End If
                End If

                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderRightWhite " & IIf(blnShowAnyDoneOn, "BorderTopWhite", "") & " XXSmall Bold'>")
                Response.Write("<input type=checkbox id='chkHDoneDt' name='chkHDoneDt' value='1' onclick='javascript:OnChkDatesAll(0)' />")
                Response.Write("</td>")

                If blnShowAnyDoneOn Then
                    Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite XXSmall Bold'>")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtHDoneDt", "hdHDoneDt", "", , , , , , "SetHdrDate(0)"))
                    Response.Write("<input type='hidden' id='hdHDoneDt2' name='hdHDoneDt2' value='' />")
                    Response.Write("</td>")
                End If

                Response.Write("</tr>")
            End If
            ' ==============================================================================================

            ' ============= Put Details ====================================================================
            intRowLoop = 0 : intSrNo = 0
            While intRowLoop < dtActivityCheckkList.Rows.Count
                strPPMGroupID = Trim(dtActivityCheckkList.Rows(intRowLoop).Item("PPMGroupID"))
                intSrNo += 1 : intSubSrNo = 0

                If Trim(strPPMGroupID) <> "" Then
                    Response.Write("<tr>")
                    ' -- Sr. No. ------------------------------------------
                    Response.Write("<td width='1%' nowrap align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>")
                    Response.Write("" & FrontObject.GetNextSrNo(intSrNo, "C") & "&nbsp;")
                    Response.Write("</td>")
                    ' -----------------------------------------------------

                    ' -- Check List Description ---------------------------
                    Response.Write("<td width='55%' colspan='2' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>")
                    Response.Write("" & dtActivityCheckkList.Rows(intRowLoop).Item("PPMGroupDs") & "")
                    Response.Write("</td>")
                    ' -----------------------------------------------------

                    ' -- Discussed Checkbox -------------------------------
                    If blnShowAnyDiscussed Then Response.Write("<td width='1%' align='center' valign='top' class='BorderRight BorderTop questext2'>&nbsp;</td>")
                    If blnShowAnyDiscussed And blnShowAnyDiscussedOn Then Response.Write("<td width='1%' align='center' valign='top' class='BorderRight BorderTop questext2'>&nbsp;</td>")
                    Response.Write("<td width='1%' align='center' valign='top' class='BorderRight BorderTop questext2'>&nbsp;</td>")
                    If blnShowAnyDoneOn Then Response.Write("<td width='1%' align='center' valign='top' class='BorderRight BorderTop questext2'>&nbsp;</td>")
                    Response.Write("<td width='39%' align='left' valign='top' class='BorderRightSilver BorderTop questext2'>&nbsp;</td>")
                    ' -----------------------------------------------------                
                    Response.Write("</tr>")
                End If

                Do While intRowLoop < dtActivityCheckkList.Rows.Count AndAlso Trim(dtActivityCheckkList.Rows(intRowLoop).Item("PPMGroupID")) = Trim(strPPMGroupID)
                    blnShowDiscussed = dtActivityCheckkList.Rows(intRowLoop).Item("ShowDiscussed") > 0
                    blnShowDiscussedOn = dtActivityCheckkList.Rows(intRowLoop).Item("ShowDiscussedOn") > 0
                    blnShowDoneOn = dtActivityCheckkList.Rows(intRowLoop).Item("ShowDoneOn") > 0

                    blnIsDiscuss = Not IsDBNull(dtActivityCheckkList.Rows(intRowLoop).Item("DiscussDt"))
                    blnIsDone = Not IsDBNull(dtActivityCheckkList.Rows(intRowLoop).Item("DoneDt"))

                    Response.Write("<tr>")
                    ' -- Sr. No. ------------------------------------------
                    intSubSrNo += 1
                    Response.Write("<td width='1%' nowrap align='right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>")
                    Response.Write("" & IIf(Trim(strPPMGroupID) = "", "", FrontObject.GetNextSrNo(intSrNo, "C") & ".") & Format(intSubSrNo, "0") & "&nbsp;")
                    Response.Write("</td>")
                    ' -----------------------------------------------------

                    ' -- Check List Applicablity --------------------------
                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type=checkbox id='chkEnable_" & intRowLoop & "' name='chkEnable_" & intRowLoop & "' value='" & intRowLoop & "' " _
                        & " " & IIf(Val(dtActivityCheckkList.Rows(intRowLoop).Item("recEnable")) > 0, " checked ", "") & " " _
                        & " " & IIf(intMode > 0, "", " disabled ") & " />")
                    Response.Write("</td>")
                    ' -----------------------------------------------------

                    ' -- Check List Description ---------------------------
                    Response.Write("<td width='54%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("" & dtActivityCheckkList.Rows(intRowLoop).Item("CheckListDescr") & "")
                    Response.Write("<input type='hidden' name='hdCheckListID_" & intRowLoop & "' id='hdCheckListID_" & intRowLoop & "' value='" & dtActivityCheckkList.Rows(intRowLoop).Item("CheckListID") & "' />")
                    Response.Write("<input type='hidden' name='hdCheckListRowID_" & intRowLoop & "' id='hdCheckListRowID_" & intRowLoop & "' value='" & dtActivityCheckkList.Rows(intRowLoop).Item("POTnACheckListRowID") & "' />")
                    Response.Write("</td>")
                    ' -----------------------------------------------------

                    ' -- Discussed Checkbox -------------------------------
                    If blnShowAnyDiscussed Then
                        Response.Write("<td width='1%' align='center' valign='top' class='BorderRight BorderTop questext2'>")
                        If blnShowDiscussed Then
                            Response.Write("<input type=checkbox id='chkDiscussDt_" & intRowLoop & "' name='chkDiscussDt_" & intRowLoop & "' value='" & intRowLoop & "' " _
                                & " " & IIf(blnIsDiscuss, " checked ", "") & " " _
                                & " " & IIf(intMode > 0, " onclick='javascript:SetRowDate(1," & intRowLoop & ")' ", " disabled ") & " />")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If
                    ' -----------------------------------------------------

                    ' -- Discussed on -------------------------------------
                    If blnShowAnyDiscussed And blnShowAnyDiscussedOn Then
                        Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                        If blnShowDiscussed And blnShowDiscussedOn Then
                            Response.Write(FrontObject.GetC1DateTextHTML("txtDiscussDt_" & intRowLoop, "hdDiscussDt_" & intRowLoop, CommonFxn.DateCheck.DateToString(dtActivityCheckkList.Rows(intRowLoop).Item("DiscussDt")), _
                                0, intMode > 0, False, , , "checkDoneDate(1," & intRowLoop & ")"))
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If
                    ' -----------------------------------------------------

                    ' -- Done Checkbox ------------------------------------
                    Response.Write("<td width='1%' align='center' valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type=checkbox id='chkDoneDt_" & intRowLoop & "' name='chkDoneDt_" & intRowLoop & "' value='" & intRowLoop & "' " _
                        & " " & IIf(blnIsDone, " checked ", "") & " " _
                        & " " & IIf(intMode > 0, " onclick='javascript:SetRowDate(0," & intRowLoop & ")' ", " disabled ") & " />")
                    Response.Write("</td>")
                    ' -----------------------------------------------------

                    ' -- Done on ------------------------------------------
                    If blnShowAnyDoneOn Then
                        Response.Write("<td width='1%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                        If blnShowDoneOn Then
                            Response.Write(FrontObject.GetC1DateTextHTML("txtDoneDt_" & intRowLoop, "hdDoneDt_" & intRowLoop, CommonFxn.DateCheck.DateToString(dtActivityCheckkList.Rows(intRowLoop).Item("DoneDt")), _
                                0, intMode > 0, False, , , "checkDoneDate(0," & intRowLoop & ")"))
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If
                    ' -----------------------------------------------------

                    ' -- Remarks ------------------------------------------
                    sVal = "javascript:fxTextArea(" & Chr(34) & "txtCheckListRemarks_" & intRowLoop & "" & Chr(34) & ", 2000, ##MODE##, 3)"
                    Response.Write("<td width='39%' align='left' valign='top' class='BorderRightSilver BorderTop questext2'>")
                    Response.Write("<textarea name='txtCheckListRemarks_" & intRowLoop & "' id='txtCheckListRemarks_" & intRowLoop & "' " _
                        & " " & IIf(intMode > 0, "", " readonly ") & " onblur='" & Replace(sVal, "##MODE##", "false") & "' onfocus='" & Replace(sVal, "##MODE##", "true") & "' " _
                        & " class='InputNoBorder questext2' style='Width:100%; visibility:" & IIf(blnIsDone Or blnIsDiscuss, "visible", "hidden") & ";' " _
                        & " rows='1' >" & Replace(Trim(dtActivityCheckkList.Rows(intRowLoop).Item("Remarks")), "'", "&#39;") & "</textarea>")
                    'Response.Write("<input type='text' name='txtCheckListRemarks_" & intRowLoop & "' id='txtCheckListRemarks_" & intRowLoop & "' " _
                    '    & " " & IIf(intMode > 0, "", " readonly ") & " " _
                    '    & " value='" & Replace(Trim(dtActivityCheckkList.Rows(intRowLoop).Item("Remarks")), "'", "&#39;") & "' " _
                    '    & " class='InputNoBorder questext2' style='Width:100%; visibility:" & IIf(blnIsDone Or blnIsDiscuss, "visible", "hidden") & ";' />")
                    Response.Write("</td>")
                    ' -----------------------------------------------------

                    Response.Write("</tr>")
                    intRowLoop += 1
                Loop
            End While
            ' ==============================================================================================

            ' ============= Put Buttons ====================================================================
            Response.Write("<tr><td colspan='" & intColCount & "' align='center' valign='middle' class='BorderTopSilver'>")
            'If intMode > 0 Then
            Response.Write("<input type='button' id='btnSaveMe' name='btnSaveMe' value='Save' onclick='SaveCheckList()' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px; margin-right: 4px' tabindex ='28' />")
            Response.Write("<input type='button' id='btnCancelMe' name='btnCancelMe' value='Exit' onclick='CloseME()' class='InputButtonBorder XXSmall' style='Width: 60px; HEIGHT: 20px' tabindex ='29' />")
            Response.Write("</td></tr>")
            ' ==============================================================================================

            Response.Write("</table>")

        End Sub
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim intLoop As Integer
            Dim strQry, strNewDtlID As String
            Dim blnHdrDirty, blnChkListDirty As Boolean

            ' -- Get Form Values ----------------------------------
            blnHdrDirty = GetTnAHdr()
            If intMode > 0 Then blnChkListDirty = GetTnACheckList()
            If Not blnHdrDirty AndAlso Not blnChkListDirty Then Exit Sub
            ' -----------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            ' -- Save POTnA Header Details ------------------------
            If blnHdrDirty Then
                strQry = " UPDATE POTnA SET " & _
                    " SubTeamMemberID = " & IIf(Trim(dtItemHdr.Rows(0).Item("SubTeamMemberID")) <> "", "'" & Trim(dtItemHdr.Rows(0).Item("SubTeamMemberID")) & "'", "NULL") & ", " & _
                    " ActualDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ActualDt"))) & ", " & _
                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " WHERE pRowID = '" & Trim(dtItemHdr.Rows(0).Item("POTnARowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Po TnA Details!!")
                    Exit Sub
                End If
                If Val(dtItemHdr.Rows(0).Item("IsCommonActivity")) > 0 Then
                    POFxn.UpdateCommonActivityDates(dtItemHdr.Rows(0), dtItemHdr.Rows(0), False)
                End If
                If Val(dtItemHdr.Rows(0).Item("IsAllocateToAll")) > 0 AndAlso Val(dtItemHdr.Rows(0).Item("IsSubTeamMemberDirty")) > 0 Then
                    AllocateToAll(Trim(dtItemHdr.Rows(0).Item("POItemDtlRowID")), Trim(dtItemHdr.Rows(0).Item("SubTeamMemberID")))
                End If
            End If
            ' -----------------------------------------------------

            ' -- Save Check-List ----------------------------------
            If intMode > 0 AndAlso blnChkListDirty Then
                For intLoop = 0 To dtActivityCheckkList.Rows.Count - 1
                    If Trim(dtActivityCheckkList.Rows(intLoop).Item("POTnACheckListRowID")) = "" Then
                        If Not IsDBNull(dtActivityCheckkList.Rows(intLoop).Item("DiscussDt")) Or Not IsDBNull(dtActivityCheckkList.Rows(intLoop).Item("DoneDt")) Then         ' Insert
                            strNewDtlID = CommonFxn.GenerateNewID("POTnACheckList")
                            strQry = " INSERT INTO POTnACheckList (pRowID, LocID, POTnAID, " & _
                                " CheckListID, CheckListDs, DiscussDt, DoneDt, Remarks, recEnable, recUser ) " & _
                                " VALUES( '" & strNewDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strPOTnARowID & "', " & _
                                " '" & Replace(Trim(dtActivityCheckkList.Rows(intLoop).Item("CheckListID")), "'", "''") & "', " & _
                                " '" & Replace(Trim(dtActivityCheckkList.Rows(intLoop).Item("CheckListDescr")), "'", "''") & "', " & _
                                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtActivityCheckkList.Rows(intLoop).Item("DiscussDt"))) & ", " & _
                                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtActivityCheckkList.Rows(intLoop).Item("DoneDt"))) & ", " & _
                                " '" & Replace(Trim(dtActivityCheckkList.Rows(intLoop).Item("Remarks")), "'", "''") & "', " & _
                                " " & Val(dtActivityCheckkList.Rows(intLoop).Item("recEnable")) & ", " & _
                                " '" & CommonFxn.User.ID & "' )"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not Insert Activity Check-List Details!!")
                                Exit Sub
                            End If
                        End If
                    Else
                        If Not IsDBNull(dtActivityCheckkList.Rows(intLoop).Item("DiscussDt")) Or Not IsDBNull(dtActivityCheckkList.Rows(intLoop).Item("DoneDt")) Then         ' Update
                            strQry = " UPDATE POTnACheckList SET " & _
                                " CheckListDs = '" & Replace(Trim(dtActivityCheckkList.Rows(intLoop).Item("CheckListDescr")), "'", "''") & "', " & _
                                " DiscussDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtActivityCheckkList.Rows(intLoop).Item("DiscussDt"))) & ", " & _
                                " DoneDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtActivityCheckkList.Rows(intLoop).Item("DoneDt"))) & ", " & _
                                " Remarks = '" & Replace(Trim(dtActivityCheckkList.Rows(intLoop).Item("Remarks")), "'", "''") & "', " & _
                                " recEnable = " & Val(dtActivityCheckkList.Rows(intLoop).Item("recEnable")) & ", " & _
                                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                                " WHERE pRowID = '" & Trim(dtActivityCheckkList.Rows(intLoop).Item("POTnACheckListRowID")) & "' "
                        Else                                                                            ' Delete
                            strQry = " DELETE POTnACheckList " & _
                                " WHERE pRowID = '" & Trim(dtActivityCheckkList.Rows(intLoop).Item("POTnACheckListRowID")) & "' "
                        End If
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            ErrorCode2Msg("Could not Update Activity Check-List Details!!")
                            Exit Sub
                        End If
                    End If
                Next

                If Val(dtItemHdr.Rows(0).Item("IsCommonActivity")) > 0 Then
                    POFxn.UpdateCommonCheckList(dtItemHdr.Rows(0), Trim(strPOTnARowID), Trim(strActivityID))
                End If
            End If
            ' -----------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            blnRefresh = True
        End Sub

        Private Function AllocateToAll(ByVal sPOItemDtlID As String, ByVal sSubTeamMemberID As String) As Boolean
            Dim sQry As String
            Dim iLoop As Integer

            sQry = " SELECT POTnA.pRowID As POTnARowID, POHdr.CustomerID, POHdr.VendorID, ISNULL(POHdr.SeasonID,'') As SeasonID, POItemHdr.ConfirmDelDt, POItemDtl.ItemID,  " & _
                " ISNULL(POItemDtl.ColorID,'') As ItemColorID, POTnA.ActivityID, '" & Trim(sSubTeamMemberID) & "' As SubTeamMemberID, " & _
                " ISNULL(gAct.numVal7, 0) As IsCommonActivity, 0 As IsEstimatedDtDirty, 0 As IsActualDtDirty, 1 As IsSubTeamMemberDirty, '' As Remarks " & _
                " FROM POTnA " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " INNER JOIN GenMst gAct on gAct.pGenRowID = POTnA.ActivityID " & _
                " WHERE POItemDtl.pRowID = '" & Trim(sPOItemDtlID) & "' AND ActualDt IS NULL " & _
                " AND (POTnA.ActivityID Like('SYS%') OR (ISNULL((Select Count(pRowID) From GenSizeGroupMst gdChk Where gdChk.GenRowID = POTnA.ActivityID),0) > 0)) " & _
                " AND POTnA.ActivityID <> '" & Trim(strActivityID) & "' "
            Dataset = CommonFxn.GetData(sQry)
            If IsNothing(Dataset) OrElse Dataset.Tables.Count < 1 OrElse Dataset.Tables(0).Rows.Count < 1 Then Return True

            For iLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                sQry = " UPDATE POTnA SET " & _
                  " SubTeamMemberID = " & IIf(Trim(sSubTeamMemberID) <> "", "'" & Trim(sSubTeamMemberID) & "'", "NULL") & ", " & _
                  " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                  " WHERE pRowID = '" & Trim(Dataset.Tables(0).Rows(iLoop).Item("POTnARowID")) & "'"
                If CommonFxn.ExecuteQuery(sQry) < 0 Then
                    ErrorCode2Msg("Could not Update PO TnA Details!!")
                    Return False
                End If
                If Val(Dataset.Tables(0).Rows(iLoop).Item("IsCommonActivity")) > 0 Then
                    POFxn.UpdateCommonActivityDates(Dataset.Tables(0).Rows(iLoop), Dataset.Tables(0).Rows(iLoop), False)
                End If
            Next
            Return True
        End Function

        Private Function GetTnAHdr() As Boolean
            Dim blnDirty As Boolean = False
            Dim dtObj As Object

            dtObj = CommonFxn.DateCheck.GetStringToDate(Request("hdActualDt"))
            If Not IsNothing(dtObj) AndAlso CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ActualDt")) <> CommonFxn.DateCheck.DateToString(dtObj) Then
                dtItemHdr.Rows(0).Item("ActualDt") = dtObj
                dtItemHdr.Rows(0).Item("IsActualDtDirty") = 1
                blnDirty = True
            End If

            If Trim(dtItemHdr.Rows(0).Item("SubTeamMemberID")) <> Trim(Request("cboSubTeamMember")) Then
                dtItemHdr.Rows(0).Item("SubTeamMemberID") = Trim(Request("cboSubTeamMember"))
                dtItemHdr.Rows(0).Item("IsSubTeamMemberDirty") = 1
                blnDirty = True
            End If

            If Val(dtItemHdr.Rows(0).Item("IsAllocateToAll")) <> Val(Request("chkAllocateToAll")) Then
                dtItemHdr.Rows(0).Item("IsAllocateToAll") = Val(Request("chkAllocateToAll"))
                blnDirty = True
            End If

            Return blnDirty
        End Function

        Private Function GetTnACheckList() As Boolean
            Dim strTemp, arrTemp(), arrval() As String
            Dim dr() As DataRow
            Dim i As Integer
            Dim blnDirty As Boolean = False

            strTemp = Trim(Request("hdSaveDtl"))
            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")

            For i = 0 To arrTemp.Length - 1
                arrval = Split(arrTemp(i), "|")
                If arrval.Length < 8 Then ReDim Preserve arrval(7)

                dr = dtActivityCheckkList.Select("CheckListID = '" & Trim(arrval(0)) & "'")
                If dr.Length < 1 Then Continue For

                dr(0).Item("POTnACheckListRowID") = Trim(arrval(1))

                If Val(arrval(2)) < 1 Then
                    dr(0).Item("DiscussDt") = DBNull.Value
                ElseIf Trim(arrval(3)) = "" Then
                    If IsDBNull(dr(0).Item("DiscussDt")) Then dr(0).Item("DiscussDt") = Now()
                Else : dr(0).Item("DiscussDt") = CommonFxn.DateCheck.GetStringToDate(arrval(3))
                End If

                If Val(arrval(4)) < 1 Then
                    dr(0).Item("DoneDt") = DBNull.Value
                ElseIf Trim(arrval(5)) = "" Then
                    If IsDBNull(dr(0).Item("DoneDt")) Then dr(0).Item("DoneDt") = Now()
                Else : dr(0).Item("DoneDt") = CommonFxn.DateCheck.GetStringToDate(arrval(5))
                End If

                dr(0).Item("Remarks") = IIf(Val(arrval(2)) > 0 Or Val(arrval(4)) > 0, Trim(arrval(6)), "")
                dr(0).Item("recEnable") = Val(arrval(7))
                dr(0).Item("recDirty") = 1
                blnDirty = True
            Next

            Return blnDirty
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
            Dim iTnAMinDays, iTnAMaxDays As Integer


            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.TnACheckList,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('POTNACHECKLIST', TnACheckList, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append(" var iActivityCheckkList_Count = " & dtActivityCheckkList.Rows.Count & ";" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' ----------------------------------------------------------------------

            ' ---- Check Actual ----------------------------------------------------
            iTnAMinDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMinDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")))
            iTnAMaxDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMaxDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")))

            sbScript.Append("function jsCheckActual(){ " & vbNewLine)
            sbScript.Append(" var oDt, sSetValue, sCompareDt;" & vbNewLine)

            ' Check Actual Date is Valid Date
            sbScript.Append(" oDt = GetObjectByID('txtActualDt'); " & vbNewLine)
            sbScript.Append(" if (oDt == null) return; " & vbNewLine)
            sbScript.Append(" ValidatingDateField(oDt, 0, 'hdActualDt', 0, 0);  " & vbNewLine)
            sbScript.Append(" if(IsBlank(oDt.value)) return; " & vbNewLine)

            If iTnAMinDays > -1 OrElse iTnAMaxDays > -1 Then
                sbScript.Append(" sSetValue = '';  " & vbNewLine)
                '  Min Limit
                If iTnAMinDays > -1 Then
                    sbScript.Append(" sCompareDt = jsDateAdd('', 0 - " & iTnAMinDays & ", 0, 0);  " & vbNewLine)
                    sbScript.Append(" if (compareDateV5(oDt.value, sCompareDt, 0) < 0) { sSetValue = sCompareDt; }  " & vbNewLine)
                End If

                ' Max Limit 
                If iTnAMaxDays > -1 Then
                    sbScript.Append(" if (IsBlank(sSetValue)) { " & vbNewLine)
                    sbScript.Append("   sCompareDt = jsDateAdd('', " & iTnAMaxDays & ", 0, 0); " & vbNewLine)
                    sbScript.Append("   if (compareDateV5(oDt.value, sCompareDt, 0) > 0) { sSetValue = sCompareDt; } " & vbNewLine)
                    sbScript.Append(" } " & vbNewLine)
                End If

                ' Set Date 
                sbScript.Append(" if (!IsBlank(sSetValue)) { " & vbNewLine)
                sbScript.Append("    oDt.value = sSetValue; " & vbNewLine)
                sbScript.Append("    SetValueByID('hdActualDt', '', oDt.value); " & vbNewLine)
                sbScript.Append("  } " & vbNewLine)
                sbScript.Append("  oDt.style.fontWeight = ((IsBlank(sSetValue)) ? '' : 'Bold'); " & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If blnRefresh Then
                sbScript.Append("SetParentAttributeByID('btnRefreshFromChild','','click',''); " & vbNewLine)
                sbScript.Append("CloseME();" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
