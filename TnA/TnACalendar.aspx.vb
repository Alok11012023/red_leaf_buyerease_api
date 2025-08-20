Imports C1.Web.UI.Controls.C1Menu

Namespace BuyerEaseBH

    Partial Class TnACalendar
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtContextInfo, dtTnADtl, dtFormConfig As New DataTable

        Public strOptionID, strFormCaption, strPOItemRowID, strPOTypeID, strPOTypeDescr, strTnAType, strContextID, strContextString, strCaptionConfigPrefix, strActivityID As String
        Public strTnADelayDays As String = ""
        Public strProductID, strBuyerID, arrContext(), strTeamCombo, strTeamMemberCombo, strAssoCombo, strUserTeam, strImageFileName, strValue As String
        Public intParentID, intTnATypeID, intMode, intRefreshParent As Integer
        Public blnTarget, blnActual, blnActualSys, blnViewCommentLog, blnRevise, blnIsTnAOwner, blnMaintainTargetRevisionLog, blnShowImage, blnNotApplicable As Boolean
        Public intCanTargetBeyondEndDate As Int16
        Public blnShowCommercialInfo, blnShowCompany, blnShowCustomer, blnShowVendor, IsSeparateProdTnA, IsPOApprovalEnabled, blnCanPlanOnHoliday As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(TnACalendar))

            'Put user code to initialize the page here
            Dim intReturnValue As Int16
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strPOItemRowID = Trim(Request("POItemRowID"))
            strContextID = Trim(Request("ContextID"))
            intParentID = Val(Request("ParentID"))
            intTnATypeID = Val(Request("TnATypeID"))

            strActivityID = Trim(Request("ActivityID"))

            If Trim(strPOItemRowID) = "" Then
                strPOItemRowID = FrontObject.RetrieveInfo("POTnA", "pRowID = '" & Trim(Request("POTnARowID")) & "' ", "POItemDtlRowID", True)
            End If


            arrContext = strContextID.Split("|")
            If arrContext.Length < 2 Then ReDim Preserve arrContext(1)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0
            If Trim(strTnADelayDays) = "" Then strTnADelayDays = FrontObject.RetrieveInfo("CompanyMaster", "1=1", " isnull(TnABackDateAcceptance,-1) ")
            'If strTnADelayDays = "-1" Then strTnADelayDays = 0
            intReturnValue = LoadData()
            If intReturnValue = -1 Then
                Response.Redirect(CommonFxn.GErrorPage)
            ElseIf intReturnValue = -11 Then
                btnRework_ServerClick(sender, e)
            Else
                btnRevise.Attributes.Add("onclick", "return ValidateRevisedTnAEndDt()")
            End If
            ErrorCode2Msg()

            Me.Title = strFormCaption
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("POTNAENTRY")

            ' ----- Load Documents Menu ----------------------------------------
            BuildDocMenu()
            BuildActivityMenus()
            ' ------------------------------------------------------------------
            BuildClientSideScript()
        End Sub
#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function
#End Region
#End Region

#Region "Ajax Method"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function FeedBackEntry(ByVal strPOItemDtlID As String, ByVal strPActivityID As String) As String
            Dim strRValue, strSQL As String
            Dim Ds As DataSet
            Dim VPOApprove As Boolean
            strRValue = "" : strSQL = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Not CommonFxn.GetOption(Trim("302009000")) Then
                Return strRValue
            End If

            VPOApprove = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~38~08")) > 0
            'Search Internal Work Order
            strSQL = "Select Ref.pRowID,Ref.VPOHdrID,Ref.MRPCOSTSheetID,Hdr.VPOTypeID "
            strSQL &= "from VPOMRPRef Ref "
            strSQL &= "Left Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID "
            strSQL &= "Left Join POMRPCostSheet MRPCs on MRPCs.pRowID=Ref.MRPCOSTSheetID "
            strSQL &= "Left Join POMRPHdr MRPHdr on MRPHdr.pRowID=MRPCs.POMRPHdrID "
            strSQL &= "Left Join POItemDTl POIDtl on POIDtl.pRowID=MRPHdr.POItemDtlID "
            strSQL &= "Left Join POItemHdr POIHdr on POIHdr.pRowID=POIDtl.POItemHdrID "
            strSQL &= "Where Hdr.VPOTypeID='36' And MRPCs.ComponentType=2 "

            strSQL &= "And POIDtl.pRowID='" & strPOItemDtlID & "' "
            strSQL &= "And MRPCs.ComponentID='" & strPActivityID & "' "
            strSQL &= "And MRPHdr.Status='70' "

            strSQL &= "And Hdr.Status='" & IIf(VPOApprove, "70", "20") & "' "


            'Search Internal Work Order

            Ds = CommonFxn.GetData(strSQL)
            If IsNothing(Ds) Then Return ""

            If Ds.Tables(0).Rows.Count > 0 Then
                strRValue &= "" & Trim(Ds.Tables(0).Rows(0).Item("MRPCOSTSheetID")) & "~" '0 Index MRP CostSheetID
                strRValue &= "" & Trim(Ds.Tables(0).Rows(0).Item("VPOHdrID")) & "" '1 VPO Header ID
            End If

            Return strRValue
        End Function
#End Region

#Region " Load Data "
        Private Function LoadData() As Int16
            Dim intLoop, intQRPlanned, intActualDtCount, intCommentCount, intEnclosureCount, intTestCount, intCheckListCount, intSubActLog, intProdCount As Integer
            Dim strSql, strSubMember As String
            Dim dtPOTeam, dtTemp As DataTable

            '----- Load Context Header --------------------------------------------------
            strSql = " Select POHdr.pRowID As POID, POHdr.POType, " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.IIPONo, POHdr.ReciptDate, POHdr.recAddDt, getdate() as SysDt, " & _
                " POHdr.OrderType, Convert(int,POHdr.Status) As POStatus, POItemHdr.Status As POItemStatus, " & _
                " Status = (Case When Convert(int,POHdr.Status) = 0 Then POItemHdr.Status Else Convert(int,POHdr.Status) End), " & _
                " POHdr.CustomerID, cust.DisplayName As CustomerName, POHdr.VendorID, vend.DisplayName As VendorName, " & _
                " SeasonDescr = (CASE WHEN ISNULL(GenSea.Abbrv,'') <> '' THEN ISNULL(GenSea.Abbrv,'') ELSE ISNULL(GenSea.MainDescr,'') END), " & _
                " ISNULL(GenTheme.MainDescr,'') As ThemeDescr,  ISNULL(POHdr.SeasonID,'') As SeasonID, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                " ISNULL(POHdr.MRTeam,'')  As MRTeamID, ISNULL(stMR.UserName,'') As MRTeam,  " & _
                " ISNULL(POHdr.LRID,'') As LRTeamID,  ISNULL(stLR.UserName,'') As LRTeam, " & _
                " ISNULL(POHdr.QRID,'') As QRTeamID, ISNULL(stQR.UserName,'') As QRTeam, " & _
                " ISNULL(POHdr.QPAID,'') QPATeamID,  ISNULL(stQPA.UserName,'') As QPATeam, " & _
                " POItemHdr.pRowID As ItemHdrRowID,ISNULL(POItemHdr.ItemID,'') As SetItemID, POItemHdr.Qty As SetQty, " & _
                " ISNULL(POItemHdr.ItemSet,'') As ItemSet, ISNULL(itmSet.ItemNo,'') As SetItemNo, " & _
                " POItemHdr.CustomerItemRef, POItemHdr.CustomerItemRef2, POItemHdr.VendorItemRef,POItemHdr.BarCodeCaption +' '+POItemHdr.UPCNo As UPCNo," & _
                " POItemHdr.CustomerItemDescr, POItemHdr.HotStatus, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt) As ShipTargetDt, " & _
                " POItemHdr.ExFactory, POItemHdr.ExtendedDt, POItemHdr.ETD AS ETDDate, " & _
                " ISNULL(Itm.IntroCode, '') As IntroCode, ISNULL(Itm.IntroCode2, '') As IntroCode2, ISNULL(Itm.ItemBriefDescr,'') as ItemBriefDescr, " & _
                " ISNULL(Itm.ImageName,'') as ImageName, Itm.ItemNo, Itm.ItemDescr, POItemDtl.ItemID, POItemDtl.QtySet, " & _
                " POItemDtl.StartDt, POItemDtl.EndDt as EndDt, POItemDtl.TnARemarks, " & _
                " ISNULL(POItemHdr.ColorID,'') As SetColorID, ISNULL(gdHdrClr.MainDescr,'') As SetColorDescr, " & _
                " ISNULL(POItemDtl.ColorID,'') As ItemColorID, ISNULL(gdDtlClr.MainDescr,'') As ItemColorDescr, " & _
                " " & _
                " ISNULL(POItemHdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID, " & _
                " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate, " & _
                " " & _
                " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = POItemHdr.pRowID) As NoOfExtension, "

            strSql &= " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode, "
            strSql &= " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, "

            strSql &= "  ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) As TnAID, " & _
                " ISNULL(TnAMst.ProdRoute,'') As TnADescr, ISNULL(TnAMst.CalenderDays,0) As TnADays, " & _
                " ISNULL((Select Count(pRowID) From POTnA Where POTnA.POItemDtlRowID = POItemDtl.pRowID),0) As POTnACount, " & _
                " GroupTesting = Case When Exists(Select 1 From GroupTestingItemHdr ih Where ih.POItemDtlID = POItemDtl.pRowID) Then 1 Else 0 End " & _
                " " & _
                " From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader co on co.pRowID = POHdr.CompanyID " & _
                " Left Join SubTeamHeader stMR on stMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader stLR on STLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader stQR on STQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader stQPA on STQPA.pRowID = POHdr.QPAID " & _
                " Left Join ItemMst itmSet on itmSet.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                " Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                " Left Join GenMst gdProd On gdProd.pGenRowID = itm.ProdID And gdProd.GenID ='035' " & _
                " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,gdProd.ChrVal2)) " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                " Left outer join GenMst GenTheme On GenTheme.pGenRowID = itm.ThemeID " & _
                " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = POItemHdr.SOItemDtlID " & _
                " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                " Where POItemDtl.pRowID = '" & strPOItemRowID & "' "

            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "

            Dataset = CommonFxn.GetData(strSql)
            dtContextInfo = Dataset.Tables(0)
            If dtContextInfo.Rows.Count < 1 Then Return -1
            '----------------------------------------------------------------------------

            '----- Parse PO Type --------------------------------------------------------
            strPOTypeID = dtContextInfo.Rows(0).Item("POType")

            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40

            blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypeID) < 50, "301015", "302015") & "011") _
                Or Not CommonFxn.GetOption(IIf(Val(strPOTypeID) < 50, "301015", "302015") & "044")

            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"
            IsSeparateProdTnA = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~52")) > 0
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0
            '------------------------------------------------------------------

            ' -- Verify TnA Owner -------------------------------------------------------------
            blnIsTnAOwner = dtContextInfo.Rows(0).Item("IsTnAOwner") > 0 And CommonFxn.User.ContactType < 1
            intCanTargetBeyondEndDate = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53"))
            If blnIsTnAOwner And intCanTargetBeyondEndDate < 1 Then intCanTargetBeyondEndDate = 1
            ' ---------------------------------------------------------------------------------

            ' -- Build Context String ---------------------------------------------------------
            strContextString = strPOTypeDescr & " "
            If Trim(dtContextInfo.Rows(0).Item("BuyerPONo")) <> "" And blnShowCustomer Then
                strContextString &= "No. " & Trim(dtContextInfo.Rows(0).Item("BuyerPONo"))
            Else
                strContextString &= "No. " & Trim(dtContextInfo.Rows(0).Item("IIPONo"))
            End If
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                strContextString &= " / Item No. " & Trim(dtContextInfo.Rows(0).Item("ItemNo"))
            Else
                    strContextString &= " / Item No. " & Trim(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("ItemNo"), 2))
                End If
            If intTnATypeID = 52 Then
                strFormCaption = "Production TnA"
            Else
                strFormCaption = "Time 'n' Activity Calendar"
            End If
            If Trim(strContextString) <> "" Then strFormCaption &= " - " & Trim(strContextString)
            ' ---------------------------------------------------------------------------------

            Dim strFileName, strFilePath As String
            strFileName = Trim(dtContextInfo.Rows(0).Item("ImageName"))
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
             & "Images\" & strFileName
            If Trim(strFileName) <> "" And UCase(Dir(strFilePath)) = UCase(strFileName) Then
                strImageFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                 & "Images/" & strFileName
            End If

            If Trim(strImageFileName) <> "" AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then : blnShowImage = True
            Else : blnShowImage = False
            End If

            '--- Load TnA Details -------------------------------------------------------------
            strSql = "Select PoTnA.pRowID As TnAID, " & _
                " ISNULL(POTnA.ItemType,'') As ItemType, Convert(int,ISNULL(POTnA.ItemType,'')) As ItemTypeID, ISNULL(sys.MainDescr,'') As ItemTypeDescr, " & _
                " ISNULL(POTnA.MaterialID,'') As MaterialID, " & _
                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Or ISNULL(POTnA.AddOnInfo,'') <> '' Then ' [' Else '' End) " & _
                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Then ISNULL(mm.ItemDescr,'') Else '' End)  " & _
                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' AND ISNULL(POTnA.AddOnInfo,'') <> '' Then ' - ' Else '' End) " & _
                "      + (Case When ISNULL(POTnA.AddOnInfo,'') <> '' Then ISNULL(POTnA.AddOnInfo,'') Else '' End)  " & _
                "      + (Case When ISNULL(mm.ItemDescr,'') <> '' Or ISNULL(POTnA.AddOnInfo,'') <> '' Then ']' Else '' End)  As MaterialDescr, " & _
                " UnitDs = (Case When ISNULL(gdUnit.Abbrv,'') <> '' Then ISNULL(gdUnit.Abbrv,'') Else ISNULL(gdUnit.MainDescr,'') End), " & _
                " " & _
                " ISNULL(mm.CategoryID,'') As CategoryID, ISNULL(gdCatg.SubDescr,'') As CategoryDescr, " & _
                " ISNULL(POTnA.ActivityID,'') As ActivityID, ISNULL(gd.MainDescr,'['+ISNULL(sys.MainDescr,'')+']') As TnADescr, " & _
                " PoTnA.NotRqd, PoTnA.Remarks, ISNULL(stHdr.UserName, '') As STDescr, " & _
                " PoTnA.PlanDt, dbo.IsHoliday(PoTnA.PlanDt) As PlanIsHoliday, ISNULL(POTnA.SubTeamMemberID,'') As SubTeamMemberID, " & _
                " PoTnA.StartEstimatedDt, PoTnA.StartEstimatedDt As OriginalStartEstimatedDt, dbo.IsHoliday(PoTnA.StartEstimatedDt) As StartIsHoliday, " & _
                " PoTnA.EstimatedDt, PoTnA.EstimatedDt As OriginalEstimatedDt, dbo.IsHoliday(PoTnA.EstimatedDt) As IsHoliday, " & _
                " ActivityDays = ISNULL((CASE WHEN POTnA.StartActualDt is not null AND DATEDIFF(dd, POTnA.StartActualDt, POTnA.EstimatedDt) >= 0 " & _
                "                   THEN DATEDIFF(dd, POTnA.StartActualDt, POTnA.EstimatedDt) " & _
                "                   ELSE DATEDIFF(dd, POTnA.StartEstimatedDt, POTnA.EstimatedDt) " & _
                "                END),0), " & _
                " 0 As EstimatedDtRevisionReason, Convert(varchar(2000),'') As EstimatedDtRevisionRemarks, " & _
                " PoTnA.ActualDt, PoTnA.StartActualDt, " & _
                " ISNULL(PoTnA.SubTeamID, '') As SubTeamID, Convert(int, PoTnA.JointResponsibilityID) As JointResponsibilityID, " & _
                " 0 as recDirty, POTnA.recEnable As IsSelected, 0 As Resubmit, PoTnA.sysEstimated, PoTnA.StartsysEstimated, " & _
                " ISNULL(gd.numVal3,0) As ActivityType, ISNULL(gd.numVal6,0) As ActivityStage, dbo.GetActivityStageDescription(gd.numVal6) As ActivityStageDescr, " & _
                " ISNULL(POTnA.ProdQty, 0) As ProdQty, ISNULL(POTnA.ReqdQty, 0) As ReqdQty, " & _
                " ISNULL(POTnA.ProdCapacity, 0) As ProdCapacity, MachineQty = ISNULL(POTnA.MachineQty, 0), " & _
                " " & _
                " ISNULL(sAct.SubID,'') As SubActivityID, ISNULL(uAct.SubDescr,ISNULL(sAct.SubDescr,'')) As SubActivityDescr, " & _
                " ISNULL(uAct.Priviledge,ISNULL(sAct.Priviledge,0)) As SubActivityJointResponsibilityID, " & _
                " SubActivityActionString = (Case When ISNULL(gd.numVal5,0) > 0 And ISNULL(sAct.MoreInfo,'') <> '' Then ISNULL(sAct.MoreInfo,'') Else ISNULL(sAct.AddOnInfo,'') End), " & _
                " POTnA.SubActEstimatedDt, Convert(datetime, null) As NullDt, " & _
                " Convert(char(2),'0') As SubActivityNextAction, Convert(varchar(50),'') As SubActivityNextActionDs, " & _
                " Convert(datetime, null) As SubActActualDt, Convert(varchar(100),'') As SubActivityNextActionRemarks, " & _
                " 0 As SubActivityDeleteLastAction, " & _
                " ISNULL(gd.numVal7, 0) As IsCommonActivity, 0 As IsEstimatedDtDirty, 0 As IsActualDtDirty, 0 As IsSubTeamMemberDirty, " & _
                " dbo.GetActivityHistory(POHdr.CustomerID, POItemDtl.ItemID, POTnA.ActivityID, POTnA.ItemType, POTnA.MaterialID, POTnA.pRowID) As ActivityHistory, " & _
                " TestValidUpto = (Case When ISNULL(gd.numVal3,0) in (1,7) " & _
                "                       Then (Select Max(ValidUpto) From POTnATesting TR1 " & _
                "                                       Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "                                       Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "                                       Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "                                       Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "                                       Where PO1.CustomerID = POHdr.CustomerID " & _
                "                                           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                "                                           And TR1.TestStatus <> 1 " & _
                "                                           And Dtl1.ItemID = POItemDtl.ItemID " & _
                "                                           And PoTnA1.ActivityID = PoTnA.ActivityID) " & _
                "                       Else Convert(datetime,null) End), " & _
                " AssoMachineCount = ISNULL((SELECT COUNT(ami.pRowID) From AssoMachineInfo ami WHERE ami.AssoID = POHdr.VendorID AND ami.ActivityID = POTnA.ActivityID),0), " & _
                " CheckListCount = ISNULL((Select Count(pRowID) From GenSizeGroupMst gdChk Where gdChk.GenRowID = POTnA.ActivityID),0), " & _
                " EnclCount = ISNULL((Select Count(*) from Enclosures e1 Where e1.ContextType = '41' And e1.ContextID = POTnA.pRowID),0), " & _
                " CommentCount = ISNULL((Select Count(pRowID) From Comment " & _
                "               Where ContextID = POTnA.pRowID And ContextType = '41'),0), 0 As CommentLog , " & _
                " POTnA.ediDt, 0 As ActualDtDirty, POTnA.recEnable As Applicable,gd.numVal10 as AddOn, AddOnText " & _
                " " & _
                " From POTnA " & _
                " Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = PoTnA.ActivityID " & _
                " Left Join sysData22 sys on sys.GenID = '03' And sys.MainID = POTnA.ItemType " & _
                " Inner Join SubTeamHeader stHdr on stHdr.pRowID  = PoTnA.SubTeamID " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " " & _
                " Left Join vwMaterialMst mm On mm.pRowID = POTnA.MaterialID " & _
                " Left join GenMst gdCatg on gdCatg.GenID='140' And gdCatg.pGenRowID = mm.CategoryID " & _
                " Left Join GenMst gdUnit on gdUnit.pGenRowID = mm.PurchUnitID " & _
                " " & _
                " Left Join sysData22 sAct On sAct.GenID='46' And Convert(int, sAct.MainID) = gd.numVal3 And sAct.SubID = POTnA.SubActDueID " & _
                " Left Join userData22 uAct On uAct.GenID=sAct.GenID And uAct.MainID = sAct.MainID And uAct.SubID = sAct.SubID " & _
                " " & _
                " Where PoTnA.PoItemDtlRowID = '" & Trim(strPOItemRowID) & "' /*And POTnA.recEnable = 1*/ "
            'strSql &= " " & IIf(strActivityID <> "", " And PoTnA.ActivityID = '" & strActivityID & "'", "")
            strSql &= " Order by ISNUll(PoTnA.StartEstimatedDt, PoTnA.EstimatedDt), PoTnA.pRowID "
            '----------------------------------------------------------------------------

            '--- Load User's Team String ------------------------------------------------
            strSql &= "     " & Chr(253) & "        " & _
                " Select SubTeamID from UserTeams Where UserID = '" & CommonFxn.User.ID & "' Group by SubTeamID "
            '----------------------------------------------------------------------------

            '--- Load TnA Test Reports --------------------------------------------------
            strSql &= "     " & Chr(253) & "        " & _
                " Select Count(*) From POTnA testTnA " & _
                " Inner Join POTnATesting t on t.POTnARowID = testTnA.pRowID " & _
                " Where testTnA.POItemDtlRowID = '" & Trim(strPOItemRowID) & "' "
            '----------------------------------------------------------------------------

            '--- Load TnA Check List Count ----------------------------------------------
            strSql &= "     " & Chr(253) & "        " & _
                " Select Count(*) From POTnA chkTnA " & _
                " Inner Join POTnACheckList t on t.POTnAID = chkTnA.pRowID " & _
                " Where chkTnA.POItemDtlRowID = '" & Trim(strPOItemRowID) & "' "
            '----------------------------------------------------------------------------

            '--- Load TnA Sub Activity Log ----------------------------------------------
            strSql &= "     " & Chr(253) & "        " & _
                " Select Count(*) From POTnA subTnA " & _
                " Inner Join POTnASubActDtl t on t.POTnAID = subTnA.pRowID " & _
                " Where subTnA.POItemDtlRowID = '" & Trim(strPOItemRowID) & "' "
            '----------------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            dtTnADtl = Dataset.Tables(0)
            If dtTnADtl.Rows.Count < 1 Then Return -11

            intTestCount = Dataset.Tables(2).Rows(0).Item(0)
            intCheckListCount = Dataset.Tables(3).Rows(0).Item(0)
            intSubActLog = Dataset.Tables(4).Rows(0).Item(0)
            '-----------------------------------------------------------------------------

            '--- Build User Team String --------------------------------------------------
            strUserTeam = ""
            For intLoop = 0 To Dataset.Tables(1).Rows.Count - 1
                strUserTeam &= "|" & Dataset.Tables(1).Rows(intLoop).Item("SubTeamID") & "|"
            Next
            '----------------------------------------------------------------------------

            ' -- Build Team Combo - Responsibilities ------------------------------------
            dtPOTeam = POFxn.GetPOTeamList(dtContextInfo.Rows(0).Item("POID"))
            strTeamCombo = ""
            For intLoop = 0 To dtPOTeam.Rows.Count - 1
                strTeamCombo &= IIf(Trim(strTeamCombo) = "", "", "|") _
                    & Trim(dtPOTeam.Rows(intLoop).Item("TeamName")) & "~" & Trim(dtPOTeam.Rows(intLoop).Item("TeamID"))
            Next
            strSubMember = ""
            dtTemp = dtTnADtl.DefaultView.ToTable(True, "SubTeamMemberID")
            For intLoop = 0 To dtTemp.Rows.Count - 1
                If Trim(dtTemp.Rows(intLoop).Item("SubTeamMemberID")) = "" OrElse strSubMember.Contains(Trim(dtTemp.Rows(intLoop).Item("SubTeamMemberID"))) Then Continue For
                strSubMember &= IIf(Trim(strSubMember) <> "", ",", "") & Trim(dtTemp.Rows(intLoop).Item("SubTeamMemberID"))
            Next

            dtPOTeam = FrontObject.FillEnableSubTeamMembers(Trim(dtContextInfo.Rows(0).Item("QRTeamID")), "", "[Not Planned]", strSubMember)
            strTeamMemberCombo = ""
            For intLoop = 0 To dtPOTeam.Rows.Count - 1
                strTeamMemberCombo &= IIf(Trim(strTeamMemberCombo) = "", "", "|") _
                    & Trim(dtPOTeam.Rows(intLoop).Item("UserName")) & "~" & Trim(dtPOTeam.Rows(intLoop).Item("pRowID"))
            Next

            strAssoCombo = "Employee~0"
            If CommonFxn.ApplicationValues.Item("NoOfCustomers") >= 0 Then
                strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Customer~1"
            End If
            If CommonFxn.ApplicationValues.Item("NoOfVendors") >= 0 Then
                strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Vendor~2"
            End If
            If CommonFxn.ApplicationValues.Item("NoOfLiasionAgencies") >= 0 Then
                strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Agencies~21"
            End If
            '----------------------------------------------------------------------------
            ' ===========================================================================================================

            ' -- Check TnA Status-T-D ---------------------------------------------------
            intQRPlanned = FrontObject.RetrieveInfo("QRPOItemDtl", "POItemDtlRowID = '" & strPOItemRowID & "' ", "Count(*)")
            intActualDtCount = dtTnADtl.Select("ActualDt is not null").Length
            intProdCount = dtTnADtl.Select("ProdQty > 0").Length
            intEnclosureCount = FrontObject.ComputeDataTable(dtTnADtl, "SUM(EnclCount)", "1=1")

            ' intActualDtCount = FrontObject.RetrieveInfo("POTnA", "POItemDtlRowID = '" & strPOItemRowID & "' And ActualDt is not Null And recEnable = 1 ", "Count(*)")
            intCommentCount = POFxn.POTnAHasComments(strPOItemRowID, CommonFxn.User.ID, POClass.CommentUnreadEnum.All, POClass.CommentForEnum.Anybody)
            '----------------------------------------------------------------------------

            ' -- User Rights ------------------------------------------------------------
            blnTarget = False : blnActual = False : blnActualSys = False
            If Val(dtContextInfo.Rows(0).Item("POItemStatus")) <= 20 _
                    And (Val(dtContextInfo.Rows(0).Item("POStatus")) = 20 Or Val(dtContextInfo.Rows(0).Item("POStatus")) = IIf(IsPOApprovalEnabled, 70, 0)) Then
                If CommonFxn.User.ContactType < 1 Then blnTarget = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
                blnActual = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "012")
                blnActualSys = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014")
            End If
            If Not blnTarget And Not blnActual Then If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") Then Return -1
            intMode = IIf(blnTarget, 2, 0)

            blnRevise = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "013")
            blnViewCommentLog = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "017")
            '----------------------------------------------------------------------------

            ' -- Set Buttons' Visibility ------------------------------------------------
            btnUpdate.Visible = (blnTarget Or blnActual)
            btnRework.Visible = blnTarget And blnIsTnAOwner And intTnATypeID < 1 And dtTnADtl.Rows.Count > 0 _
                And (intActualDtCount + intCommentCount + intEnclosureCount + intQRPlanned + intTestCount + intCheckListCount + intSubActLog + intProdCount = 0) _
                And Val(dtContextInfo.Rows(0).Item("GroupTesting")) = 0 And CommonFxn.GetOption(Trim("301015022"))

            btnRevise.Visible = blnTarget And blnIsTnAOwner And blnRevise And intTnATypeID < 1 And dtTnADtl.Rows.Count > 0 _
                And (intActualDtCount + intCommentCount + intEnclosureCount + intQRPlanned + intTestCount + intCheckListCount + intSubActLog + intProdCount > 0)

            blnMaintainTargetRevisionLog = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~54")) < 1 _
                And (intActualDtCount + intCommentCount + intEnclosureCount + intQRPlanned + intTestCount + intCheckListCount + intSubActLog + intProdCount > 0)
            btnNotApplicable.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "063")
            '----------------------------------------------------------------------------

            Return 0
        End Function
        Private Sub BuildDocMenu()
            mnuDocPrint.DisplayVisible = Trim(strPOItemRowID) <> "" And CommonFxn.User.ContactType < 1
            If Not mnuDocPrint.DisplayVisible Then Exit Sub

            ' --- Compliance ---------------------------------
            Dim blnCompliant As Boolean
            blnCompliant = POFxn.IsVendorCompliant(dtContextInfo.Rows(0).Item("CustomerID"), dtContextInfo.Rows(0).Item("VendorID"))
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) > 0 Then Exit Sub
            ' ------------------------------------------------
            mnuDocPrint.Items.Clear()
            Dim c1MenuItem As New C1MenuItem
            c1MenuItem = FrontObject.CreateC1MenuItem(0, "Compliance: " & IIf(blnCompliant, "Pass", "Fail"), "javascript:jsCallMasterForm('CMPL_CUST_VEN','" & dtContextInfo.Rows(0).Item("CustomerID") & "', '" & dtContextInfo.Rows(0).Item("VendorID") & "', '" & strOptionID & "')")
            mnuDocPrint.Items.Add(c1MenuItem)

            If Val(strPOTypeID) <> 41 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(1, "Print Calendar", "javascript:jsCallMasterForm('REPORTVIEWER','PRINTTNA','" & Trim(strPOItemRowID) & "|0|0|" & strPOTypeID & "|" & intTnATypeID & "|0," & strOptionID & "')")
                mnuDocPrint.Items.Add(c1MenuItem)

                FrontObject.CreateChildC1MenuItem(c1MenuItem, 1, "Target Date Wise", "javascript:jsCallMasterForm('REPORTVIEWER','PRINTTNA','" & Trim(strPOItemRowID) & "|0|0|" & strPOTypeID & "|" & intTnATypeID & "|0," & strOptionID & "')")
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 2, "Activity Group Wise", "javascript:jsCallMasterForm('REPORTVIEWER','PRINTTNA','" & Trim(strPOItemRowID) & "|0|0|" & strPOTypeID & "|" & intTnATypeID & "|1," & strOptionID & "')")

                c1MenuItem = FrontObject.CreateC1MenuItem(2, "Print Calendar w/Comments", "javascript:jsCallMasterForm('REPORTVIEWER','PRINTTNA','" & Trim(strPOItemRowID) & "|1|0|" & strPOTypeID & "|" & intTnATypeID & "," & strOptionID & "')")
                mnuDocPrint.Items.Add(c1MenuItem)
                Exit Sub
            End If

            ' --- Build Menu ---------------------------------
            c1MenuItem = FrontObject.CreateC1MenuItem(1, "Print Calendar", DBNull.Value.ToString)
            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 101, "Print Complete Calendar w/o Comments", "javascript:jsCallMasterForm('REPORTVIEWER','PRINTTNA','" & Trim(strPOItemRowID) & "|0|0|" & strPOTypeID & "|" & intTnATypeID & "," & strOptionID & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 102, "Print Calendar for Customer w/o Comments", "javascript:jsCallMasterForm('REPORTVIEWER','PRINTTNA','" & Trim(strPOItemRowID) & "|0|1|" & strPOTypeID & "|" & intTnATypeID & "," & strOptionID & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 103, "Print Calendar for Vendor w/o Comments", "javascript:jsCallMasterForm('REPORTVIEWER','PRINTTNA','" & Trim(strPOItemRowID) & "|0|2|" & strPOTypeID & "|" & intTnATypeID & "," & strOptionID & "')")
            mnuDocPrint.Items.Add(c1MenuItem)
            c1MenuItem = FrontObject.CreateC1MenuItem(2, "Print Calendar w/Comments", DBNull.Value.ToString)
            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 201, "Print Complete Calendar w/Comments", "javascript:jsCallMasterForm('REPORTVIEWER','PRINTTNA','" & Trim(strPOItemRowID) & IIf(Val(strPOTypeID) = 41, "|1|0", "") & "|" & strPOTypeID & "|" & intTnATypeID & "," & strOptionID & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 202, "Print Calendar for Customer w/Comments", "javascript:jsCallMasterForm('REPORTVIEWER','PRINTTNA','" & Trim(strPOItemRowID) & IIf(Val(strPOTypeID) = 41, "|1|1", "") & "|" & strPOTypeID & "|" & intTnATypeID & "," & strOptionID & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 203, "Print Calendar for Vendor w/Comments", "javascript:jsCallMasterForm('REPORTVIEWER','PRINTTNA','" & Trim(strPOItemRowID) & IIf(Val(strPOTypeID) = 41, "|1|2", "") & "|" & strPOTypeID & "|" & intTnATypeID & "," & strOptionID & "')")
            mnuDocPrint.Items.Add(c1MenuItem)
            ' -----------------------------------------------
            mnuDocPrint.ClickToOpen = CBool(CommonFxn.User.ScreenType)

        End Sub
        Private Sub BuildActivityMenus()
            Dim strSql As String

            '--- Fill Activity Menu ------------------------
            strSql = "Select 1 As id, Convert(int, null) As Parent_ID, " & _
                " Convert(varchar(255), 'Add an Activity') As Title, " & _
                " 'javascript:TnACalendar_OpenActivityHelp(''''," & intTnATypeID & ")' As URL, Convert(varchar(255), '') As Image, 1 As Sequence " & _
                " Where 1=1 " & _
                "           UNION               " & _
                " Select m.MatID As id, 1 As Parent_ID, ''+REPLACE(m.MatDs,'''', '&#39')+'' As Title, " & _
                " 'javascript:TnACalendar_OpenActivityHelp('''+REPLACE( m.ItemDescr,'''', '&#39')+''',0)' As URL, " & _
                 " Convert(varchar(255), '') As Image, 100+m.MatID As Sequence " & _
                " From ( Select DISTINCT 2 + Convert(int, Substring(ISNULL(POTnA.MaterialID,''),4,7)) As MatID, " & _
                "           ISNULL(mm.ItemDescr,'') + (Case ISNULL(POTnA.AddOnInfo,'') When '' Then '' Else + ', ' + ISNULL(POTnA.AddOnInfo,'') End) As MatDs, " & _
                "           ISNULL(mm.ItemTypeID,'') +'|'+ ISNULL(sys.MainDescr,'') +'|'+ ISNULL(mm.CategoryDs,'')  +'|'+ ISNULL(mm.ItemDescr,'')+ (Case ISNULL(POTnA.AddOnInfo,'') When '' Then '' Else + ', ' + ISNULL(POTnA.AddOnInfo,'') End) +'|'+ ISNULL(mm.CategoryID,'') +'|'+ ISNULL(POTnA.MaterialID,'') As ItemDescr " & _
                "           FROM POTnA " & _
                "           INNER JOIN vwMaterialMst mm On mm.pRowID = POTnA.MaterialID " & _
                "           LEFT JOIN sysData22 sys on sys.GenID = '03' And sys.MainID = mm.ItemTypeID  " & _
                "           WHERE PoTnA.PoItemDtlRowID = '" & Trim(strPOItemRowID) & "' And POTnA.recEnable = 1 " & _
                "               " & IIf(intTnATypeID = 52, "And Convert(int, mm.ItemTypeID) Between 1 And 11 ", "") & " " & _
                "       ) m " & _
                "           UNION               " & _
                " Select m.MatID As id, 1 As Parent_ID, ''+REPLACE(m.MatDs,'''', '&#39')+'' As Title, " & _
                " 'javascript:TnACalendar_OpenActivityHelp('''+REPLACE( m.ItemDescr,'''', '&#39')+''',0)' As URL, " & _
                 " Convert(varchar(255), '') As Image, 100+m.MatID As Sequence " & _
                " From ( Select DISTINCT 2 + Convert(int, Substring(ISNULL(cs.MaterialID,''),4,7)) As MatID, " & _
                "           ISNULL(mm.ItemDescr,'') + (Case ISNULL(cs.AddOnInfo,'') When '' Then '' Else + ', ' + ISNULL(cs.AddOnInfo,'') End) As MatDs, " & _
                "           ISNULL(mm.ItemTypeID,'') +'|'+ ISNULL(sys.MainDescr,'') +'|'+ ISNULL(mm.CategoryDs,'')  +'|'+ ISNULL(mm.ItemDescr,'')+ (Case ISNULL(cs.AddOnInfo,'') When '' Then '' Else + ', ' + ISNULL(cs.AddOnInfo,'') End) +'|'+ ISNULL(mm.CategoryID,'') +'|'+ ISNULL(cs.MaterialID,'') As ItemDescr " & _
                "           FROM POTnA " & _
                "           INNER JOIN POItemDtl dtl on dtl.pRowID = POTnA.POItemDtlRowID " & _
                "           INNER JOIN ItemCostsheet cs on cs.ItemID = dtl.ItemID AND ISNULL(cs.MaterialID, '') <>'' " & _
                "           INNER JOIN vwMaterialMst mm On mm.pRowID = cs.MaterialID " & _
                "           LEFT JOIN sysData22 sys on sys.GenID = '03' And sys.MainID = mm.ItemTypeID  " & _
                "           WHERE PoTnA.PoItemDtlRowID = '" & Trim(strPOItemRowID) & "' And POTnA.recEnable = 1 " & _
                "               " & IIf(intTnATypeID = 52, "And Convert(int, mm.ItemTypeID) Between 1 And 11 ", "") & " " & _
                "       ) m " & _
                " Order by ID "
            Dataset = CommonFxn.GetData(strSql)

            Try
                '' mnuAddActivity.Items.Clear()
                FrontObject.CreateC1Menu(mnuAddActivity, Dataset.Tables(0).DefaultView())
            Catch ex As Exception
            End Try
            mnuAddActivity.DisplayVisible = blnTarget And blnIsTnAOwner And CommonFxn.User.ContactType < 1
            '-----------------------------------------------

        End Sub
#End Region

#Region " Display Header "
        Public Sub DisplayPOHeader()
            Dim iVal As Integer
            Dim strBPOAnchor, strPOIAnchor As String
            Dim bLocked As Boolean

            bLocked = (Val(dtContextInfo.Rows(0).Item("POStatus")) > 20 AndAlso Val(dtContextInfo.Rows(0).Item("POStatus")) < 70) OrElse Val(dtContextInfo.Rows(0).Item("POItemStatus")) > 20

            strBPOAnchor = "jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")"
            strPOIAnchor = "jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")"


            Response.Write("<input type='hidden' id='blnGraceDay' value='" + strTnADelayDays + "' name='blnGraceDay'>")
            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")

            If intParentID = 0 Then
                Response.Write("<tr class='GroupHead' height='20'>")
                Response.Write("<td colspan='" & IIf(blnShowImage, "10", "6") & "'>&nbsp;" & strFormCaption & "&nbsp;</td>")
                Response.Write("<td align='right'>")
                Response.Write("<input id='btnClose' class='InputTopButton' onclick='javascript:CloseME()' type='button' value='Exit' name='btnClose'>&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            ' -- Customer, Buyer PO No. & Date --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderTop BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowCustomer, "Customer", "Company") & "&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom'>")
            If blnShowCustomer Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CustomerName") & "</a>")
            Else
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CompanyName") & "</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:" & strBPOAnchor & "' class='questions'>")
            Response.Write("" & dtContextInfo.Rows(0).Item("BuyerPONo") & "")
            Response.Write("</a>&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderTop BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date&nbsp;</td>")
            Response.Write("<td width='26%' nowrap align='left' valign='middle' class='BorderTop BorderBottom questext2'>")
            Response.Write("<a href='javascript:" & strBPOAnchor & "' class='questions'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("BuyerPODt")) & "")
            Response.Write("</a>&nbsp;</td>")

            '' Days
            Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderTop BorderRightSilver BorderBottom questext2'>&nbsp;</td>")

            If blnShowImage Then
                iVal = 8
                If dtContextInfo.Rows(0).Item("ItemID") <> Trim(dtContextInfo.Rows(0).Item("SetItemID")) Then iVal += 1

                Response.Write("<td rowspan='" & iVal & "' colspan='4' width='25%' align='center' valign='top' class='BorderRight BorderBottom'>")
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                       & "Images\" & Trim(dtContextInfo.Rows(0).Item("ImageName"))
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                       "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                       "&Width=180&Height=150"
                Response.Write("<img border='0' alt='' name='sketch' src='" & strValue & "' onclick='window.open(" & Chr(34) & strImageFileName & Chr(34) & ")' style='cursor:pointer'>")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Vendor, PO No. & Receipt Date --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            If blnShowVendor Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("VendorName") & "</a>")
            Else
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions'>" & dtContextInfo.Rows(0).Item("CompanyName") & "</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "72~31~31", "72~21~21"))) & "&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("POID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")' class='AncHomePage'>")
            Response.Write(Trim(dtContextInfo.Rows(0).Item("IIPONo")) & "</a>")
            If dtContextInfo.Rows(0).Item("OrderType") > 0 Then Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat") & IIf((Not IsPOApprovalEnabled And dtContextInfo.Rows(0).Item("POStatus") > 0) Or (IsPOApprovalEnabled And dtContextInfo.Rows(0).Item("POStatus") < 70), " /", "") & "</sup></span>")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("POStatus") = 65, "Closed", IIf(dtContextInfo.Rows(0).Item("POStatus") = 50, "Cancel", IIf(dtContextInfo.Rows(0).Item("POStatus") = 70, "Approved", IIf(dtContextInfo.Rows(0).Item("POStatus") = 20, "On Hold", IIf(IsPOApprovalEnabled, "Pending", ""))))) & "</sup></span>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottomSilver questext2'>&nbsp;" & IIf(blnShowCustomer, "Receipt Date", "Issue Date") & "&nbsp;</td>")
            Response.Write("<td width='26%' nowrap align='left' valign='middle' class='BorderBottomSilver questext2'>")
            Response.Write("<a href='javascript:" & strBPOAnchor & "' class='questions'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ReciptDate")) & "")
            Response.Write("</a>&nbsp;</td>")

            '' Days
            Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderRightSilver BorderBottomSilver questext2'>" & IIf(bLocked, "", "days") & "&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Customer Item Ref, Item Code, & Delivery Date -----------------------------
            Response.Write("<tr>")
            '' Customer Item Ref
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")), Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32"))) & "")
            Response.Write("&nbsp;<img style='cursor: pointer' alt='Set Item Visibility' " _
                & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtContextInfo.Rows(0).Item("HotStatus"))) & "' " _
                & " " & IIf(blnTarget, "onclick='TogglePOItemVisibility(this," & Chr(34) & Trim(dtContextInfo.Rows(0).Item("ItemHdrRowID")) & Chr(34) & ", " & Val(CommonFxn.GetValidationValue(10)) & ")' ", "") & " " _
                & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderRight BorderBottom'>")
            Response.Write("<a href='javascript:" & strPOIAnchor & "' class='AncHomePage'>" & IIf(InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0, dtContextInfo.Rows(0).Item("VendorItemRef"), dtContextInfo.Rows(0).Item("CustomerItemRef")) & "</a>")
            Response.Write("&nbsp;</td>")

            '' Item No.
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Code&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                Response.Write("<a href='javascript:" & strPOIAnchor & "' class='AncHomePage'>" & Trim(dtContextInfo.Rows(0).Item("ItemNo")) & "</a>")
            Else
                Response.Write("<a href='javascript:" & strPOIAnchor & "' class='AncHomePage'>" & FrontObject.removeZeros(dtContextInfo.Rows(0).Item("ItemNo"), 2) & "</a>")
            End If
            If Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) <> "" Then Response.Write(" (" & Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) & ")")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("POItemStatus") = 65, "Closed", IIf(dtContextInfo.Rows(0).Item("POItemStatus") = 50, "Cancel", IIf(dtContextInfo.Rows(0).Item("POItemStatus") = 20, "On Hold", ""))) & "</sup></span>")
            Response.Write("&nbsp;</td>")

            '' Delivery Date
            If blnShowCommercialInfo Then
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
                Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "")
                Response.Write("&nbsp;</td>")
                Response.Write("<td width='26%' nowrap align='left' valign='middle' class='BorderBottom questext2'>")
                Response.Write("<a href='javascript:" & strPOIAnchor & "' class='questions'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("DeliveryDt")) & "")
                Response.Write("</a>&nbsp;</td>")

            Else            '' Empty Space
                Response.Write("<td colspan='2' width='30%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;</td>")
            End If

            '' Days
            iVal = 0 : If blnShowCommercialInfo AndAlso Not IsDBNull(dtContextInfo.Rows(0).Item("DeliveryDt")) Then iVal = CommonFxn.DateCheck.GetDatesDifference(DateTime.Now, dtContextInfo.Rows(0).Item("DeliveryDt"))
            Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderBottom BorderRightSilver BorderBottom " & IIf(bLocked OrElse iVal > 0, "questext2", "ErrorMessage") & " Bold'>")
            Response.Write("&nbsp;" & IIf(bLocked OrElse iVal = 0, "", Format(iVal, "##,##0")) & "&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Vendor Item Ref, Season  & Confirm Delivery Date ------------------------
            Response.Write("<tr>")

            If InStr("__71__76__", "_" & Format(Val(strPOTypeID), "00") & "_") > 0 Then     '' Customer Order Ref
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Customer Order Ref.&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderRight BorderBottom'>")
                If Trim(dtContextInfo.Rows(0).Item("SOItemDtlID")) <> "" Then
                    Response.Write("<a href='javascript:" & strPOIAnchor & ")' class='questions'>")
                    Response.Write(IIf(Trim(dtContextInfo.Rows(0).Item("SOBuyerPONo")) <> "", Trim(dtContextInfo.Rows(0).Item("SOBuyerPONo")), Trim(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("SOID"), 3))))
                    If Not IsDBNull(dtContextInfo.Rows(0).Item("SODeliveryDate")) Then
                        Response.Write(" Deliver by: " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("SODeliveryDate")))
                    ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("SOReciptDate")) Then
                        Response.Write(" Received on: " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("SOReciptDate")))
                    End If
                    Response.Write("</a>")
                End If
                Response.Write("&nbsp;</td>")

            ElseIf InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1 Then     '' Vendor Item Ref
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;")
                Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & "")
                Response.Write("&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderRight BorderBottom'>")
                Response.Write("<a href='javascript:" & strPOIAnchor & ")' class='AncHomePage'>" & dtContextInfo.Rows(0).Item("VendorItemRef") & "</a>")
                Response.Write("&nbsp;</td>")

            Else            '' Empty Space
                Response.Write("<td colspan='2' width='40%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;</td>")
            End If

            '' Season
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Season&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("" & dtContextInfo.Rows(0).Item("SeasonDescr") & "</a>")
            Response.Write("&nbsp;</td>")

            '' Confirm Delivery Date
            If blnShowCommercialInfo Then
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
                Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "")
                Response.Write("&nbsp;</td>")
                Response.Write("<td width='26%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a href='javascript:" & strPOIAnchor & "' class='questions'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ConfirmDelDt")) & "")
                Response.Write("</a>&nbsp;</td>")
            Else            '' Empty Space
                Response.Write("<td colspan='2' width='30%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;</td>")
            End If

            '' Days
            iVal = 0 : If blnShowCommercialInfo AndAlso Not IsDBNull(dtContextInfo.Rows(0).Item("ConfirmDelDt")) Then iVal = CommonFxn.DateCheck.GetDatesDifference(DateTime.Now, dtContextInfo.Rows(0).Item("ConfirmDelDt"))
            Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderBottom BorderRightSilver BorderBottom " & IIf(bLocked OrElse iVal > 0, "questext2", "ErrorMessage") & " Bold'>")
            Response.Write("&nbsp;" & IIf(bLocked OrElse iVal = 0, "", Format(iVal, "##,##0")) & "&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Item Brief Descr, Theme, Shipment Target Date ----------------------------
            Response.Write("<tr>")

            '' Item Brief Descr
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "&nbsp;</td>")
            Response.Write("<td width='38%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")' class='questions'>")
            Response.Write("" & dtContextInfo.Rows(0).Item("ItemBriefDescr") & "</a>")
            Response.Write("</a>&nbsp;</td>")

            '' Theme
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")' class='questions'>")
            Response.Write("" & dtContextInfo.Rows(0).Item("ThemeDescr") & "")
            Response.Write("</a>&nbsp;</td>")

            '' Shipment Target Date
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='26%' nowrap align='left' valign='middle' class='BorderBottom questext2'>")
            Response.Write("<a href='javascript:" & strPOIAnchor & "' class='questions'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ShipTargetDt")) & "")
            Response.Write("</a>&nbsp;</td>")

            '' Days
            iVal = 0 : If Not IsDBNull(dtContextInfo.Rows(0).Item("ShipTargetDt")) Then iVal = CommonFxn.DateCheck.GetDatesDifference(DateTime.Now, dtContextInfo.Rows(0).Item("ShipTargetDt"))
            Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderBottom BorderRightSilver BorderBottom " & IIf(bLocked OrElse iVal > 0, "questext2", "ErrorMessage") & " Bold'>")
            Response.Write("&nbsp;" & IIf(bLocked OrElse iVal = 0, "", Format(iVal, "##,##0")) & "&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Set Description, Set Qty, ETD --------------------------------------------
            If dtContextInfo.Rows(0).Item("ItemID") <> Trim(dtContextInfo.Rows(0).Item("SetItemID")) Then
                Response.Write("<tr>")
                '' Set Description
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Set Description&nbsp;</td>")
                Response.Write("<td width='38%' align='left' valign='middle' class='BorderRight BorderBottom'>")
                If Trim(dtContextInfo.Rows(0).Item("SetItemID")) <> "" Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("SetItemID") & Chr(34) & ")' class='questions'>")
                If Trim(dtContextInfo.Rows(0).Item("SetItemID")) = "" Then
                    Response.Write(dtContextInfo.Rows(0).Item("ItemSet"))
                Else : Response.Write(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("SetItemNo"), 2))
                End If
                If Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) <> "" Then Response.Write(" (" & Trim(dtContextInfo.Rows(0).Item("SetColorDescr")) & ")")
                Response.Write("</a>&nbsp;</td>")

                '' Set Qty
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Set Quantity&nbsp;</td>")
                Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a href='javascript:" & strPOIAnchor & "' class='AncHomePage'>")
                Response.Write("" & Format(dtContextInfo.Rows(0).Item("SetQty"), "##,##0") & "")
                Response.Write("&nbsp;</td>")

                '' ETD
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
                Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "")
                Response.Write("&nbsp;</td>")
                Response.Write("<td width='26%' nowrap align='left' valign='middle' class='BorderBottom questext2'>")
                Response.Write("<a href='javascript:" & strPOIAnchor & "' class='questions'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ETDDate")) & "")
                Response.Write("</a>&nbsp;</td>")

                '' Days
                iVal = 0 : If Not IsDBNull(dtContextInfo.Rows(0).Item("ETDDate")) Then iVal = CommonFxn.DateCheck.GetDatesDifference(DateTime.Now, dtContextInfo.Rows(0).Item("ETDDate"))
                Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderBottom BorderRightSilver BorderBottom " & IIf(bLocked OrElse iVal > 0, "questext2", "ErrorMessage") & " Bold'>")
                Response.Write("&nbsp;" & IIf(bLocked OrElse iVal = 0, "", Format(iVal, "##,##0")) & "&nbsp;</td>")

                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------------------------

            ' -- Item Description, Qty, Ex Factory ----------------------------------------
            Response.Write("<tr>")
            '' Item Description
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Item Description&nbsp;</td>")
            Response.Write("<td width='38%' align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")' class='questions'>")
            Response.Write(dtContextInfo.Rows(0).Item("ItemDescr"))
            If Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) <> "" Then Response.Write(" (" & Trim(dtContextInfo.Rows(0).Item("ItemColorDescr")) & ")")
            Response.Write("</a>&nbsp;</td>")

            '' Item Qty
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Quantity&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:" & strPOIAnchor & "' class='AncHomePage'>")
            Response.Write("" & Format(dtContextInfo.Rows(0).Item("SetQty") * dtContextInfo.Rows(0).Item("QtySet"), "##,##0") & "")
            Response.Write("&nbsp;</td>")

            '' Ex Factory
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;")
            Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='26%' nowrap align='left' valign='middle' class='BorderBottom questext2'>")
            Response.Write("<a href='javascript:" & strPOIAnchor & "' class='questions'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ExFactory")) & "")
            Response.Write("</a>&nbsp;</td>")

            '' Days
            iVal = 0 : If Not IsDBNull(dtContextInfo.Rows(0).Item("ExFactory")) Then iVal = CommonFxn.DateCheck.GetDatesDifference(DateTime.Now, dtContextInfo.Rows(0).Item("ExFactory"))
            Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderBottom BorderRightSilver BorderBottom " & IIf(bLocked OrElse iVal > 0, "questext2", "ErrorMessage") & " Bold'>")
            Response.Write("&nbsp;" & IIf(bLocked OrElse iVal = 0, "", Format(iVal, "##,##0")) & "&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- ________________, UPC, Extended Date -------------------------------------
            Response.Write("<tr>")
            ' '' 
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Production Route&nbsp;</td>")
            Response.Write("<td width='38%' align='left' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("&nbsp;</td>")

            '' UPC
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Bar Code&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a href='javascript:" & strPOIAnchor & "' class='AncHomePage'>")
            Response.Write("" & dtContextInfo.Rows(0).Item("UPCNo") & "</a>")
            Response.Write("&nbsp;</td>")

            '' Extended Date
            If blnShowCommercialInfo Then
                Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                If dtContextInfo.Rows(0).Item("NoOfExtension") > 0 Then
                    Response.Write("&nbsp;" & FrontObject.GetNthString(dtContextInfo.Rows(0).Item("NoOfExtension")))
                End If
                Response.Write("&nbsp;Delivery Extn.&nbsp;</td>")

                Response.Write("<td width='26%' nowrap align='left' valign='middle' class='BorderBottom questext2'>")
                If IsDBNull(dtContextInfo.Rows(0).Item("ExtendedDt")) Then
                    Response.Write("&nbsp;- None -&nbsp;")
                Else
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ExtendedDt")) & "")
                End If
                Response.Write("&nbsp;<img style='cursor: pointer' onclick='javascript:jsCallMasterForm(" & Chr(34) & "EXDLY" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("ItemHdrRowID") & Chr(34) & "," & Chr(34) & IIf(Val(strPOTypeID) > 50, "302015000", "301015000") & Chr(34) & ")' alt='Delivery Extension(s)' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/redo.gif' name='imgDlyExtn' TabIndex='83'>")
                Response.Write("&nbsp;</td>")
            Else            '' Empty Space
                Response.Write("<td colspan='2' width='30%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;</td>")
            End If

            '' Days
            iVal = 0 : If Not IsDBNull(dtContextInfo.Rows(0).Item("ExtendedDt")) Then iVal = CommonFxn.DateCheck.GetDatesDifference(DateTime.Now, dtContextInfo.Rows(0).Item("ExtendedDt"))
            Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderBottom BorderRightSilver BorderBottom " & IIf(bLocked OrElse iVal > 0, "questext2", "ErrorMessage") & " Bold'>")
            Response.Write("&nbsp;" & IIf(bLocked OrElse iVal = 0, "", Format(iVal, "##,##0")) & "&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            ' -- Production Route, TnA Start Date, & TnA End Date -------------------------
            Response.Write("<tr>")
            '' Production Route
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Production Route&nbsp;</td>")
            Response.Write("<td width='38%' align='left' valign='middle' class='BorderRight BorderBottom'>")
            If Trim(dtContextInfo.Rows(0).Item("TnAID")) <> "" Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "TNA" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("TnAID") & Chr(34) & ")' class='questions'>")
                Response.Write("" & dtContextInfo.Rows(0).Item("TnADescr") & "")
                Response.Write("</a>")
                If Val(dtContextInfo.Rows(0).Item("TnADays")) > 0 Then Response.Write(" <sup class='questext2 Bold'>" & Format(dtContextInfo.Rows(0).Item("TnADays"), "##,##0") & " days</sup>")
            End If
            Response.Write("&nbsp;</td>")

            iVal = CommonFxn.DateCheck.GetDatesDifference(dtContextInfo.Rows(0).Item("StartDt"), dtContextInfo.Rows(0).Item("EndDt"))
            '' TnA Start Date
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Start Date&nbsp;</td>")
            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("StartDt")) & "")
            If iVal > 0 Then
                Response.Write(" <sup class='" & IIf(iVal < Val(dtContextInfo.Rows(0).Item("TnADays")), "ErrorMessage ", "") & "Bold'>")
                Response.Write("" & Format(iVal, "##,##0") & " days</sup>")
            End If
            Response.Write("&nbsp;</td>")

            '' TnA End Date
            Response.Write("<td width='2%' nowrap align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;End Date&nbsp;</td>")

            Response.Write("<td width='26%' nowrap align='left' valign='middle' class='BorderBottom questext2 Bold'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("EndDt")) & "")
            Response.Write("&nbsp;</td>")

            '' Days
            iVal = 0 : If Not IsDBNull(dtContextInfo.Rows(0).Item("EndDt")) Then iVal = CommonFxn.DateCheck.GetDatesDifference(DateTime.Now, dtContextInfo.Rows(0).Item("EndDt"))
            Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderBottom BorderRightSilver BorderBottom " & IIf(bLocked OrElse iVal > 0, "questext2", "ErrorMessage") & " Bold'>")
            Response.Write("&nbsp;" & IIf(bLocked OrElse iVal = 0, "", Format(iVal, "##,##0")) & "&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------------------

            Response.Write("<tr><td colspan='" & IIf(blnShowImage, "10", "6") & "' class='FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Display Data "
        Protected Function BuildClientSideScript_TnACalendar() As String
            Dim iLoop, intTestValid, intLastActivityAssoType, intUnreadComment, iTnAMinDays, iTnAMaxDays As Integer
            Dim strSomeScript, strSubActLogString, strTargetRevisionLogString, strDeliveryTargetLimit, strDeliveryTargetCaption As String
            Dim blnIsTeam, blnIsNextSATeam, blnIsLastSATeam As Boolean
            Dim dProdTimeProjections As Double

            strSomeScript = ""
            iTnAMinDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMinDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")))
            iTnAMaxDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMaxDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")))

            ' ---------- Build Array ----------------------------------------------------------------------
            strSomeScript &= " TnACalendar_SubTeamTypeArray = new Array( " _
                & " '" & Trim(dtContextInfo.Rows(0).Item("MRTeamID")) & "', " _
                & " '" & IIf(Trim(dtContextInfo.Rows(0).Item("LRTeamID")) <> "", Trim(dtContextInfo.Rows(0).Item("LRTeamID")), Trim(dtContextInfo.Rows(0).Item("MRTeamID"))) & "', " _
                & " '" & IIf(Trim(dtContextInfo.Rows(0).Item("QRTeamID")) <> "", Trim(dtContextInfo.Rows(0).Item("QRTeamID")), Trim(dtContextInfo.Rows(0).Item("MRTeamID"))) & "', " _
                & " '" & IIf(Trim(dtContextInfo.Rows(0).Item("QPATeamID")) <> "", Trim(dtContextInfo.Rows(0).Item("QPATeamID")), Trim(dtContextInfo.Rows(0).Item("MRTeamID"))) & "' " _
                & " );"
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Initiate JS ----------------------------------------------------------------------
            strDeliveryTargetCaption = "" : strDeliveryTargetLimit = ""
            If intCanTargetBeyondEndDate < 1 And Not IsDBNull(dtContextInfo.Rows(0).Item("EndDt")) Then
                strDeliveryTargetCaption = "TnA End Date"
                strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("EndDt"))
            ElseIf intCanTargetBeyondEndDate < 2 And Not IsDBNull(dtContextInfo.Rows(0).Item("ExtendedDt")) Then
                strDeliveryTargetCaption = "Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~22"))
                strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ExtendedDt"))
            ElseIf intCanTargetBeyondEndDate < 2 And Not IsDBNull(dtContextInfo.Rows(0).Item("ConfirmDelDt")) Then
                strDeliveryTargetCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~22"))
                strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ConfirmDelDt"))
            ElseIf intCanTargetBeyondEndDate < 3 And Not IsDBNull(dtContextInfo.Rows(0).Item("ETDDate")) Then
                strDeliveryTargetCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~25")) & " Date"
                strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ETDDate"))
            End If
            'If blnIsTnAOwner < 1 And Not IsDBNull(dtContextInfo.Rows(0).Item("EndDt")) Then
            '    strDeliveryTargetCaption = "TnA End Date"
            '    strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("EndDt"))
            'End If
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("TnACalendarJS", "TnACalendar.js")


            strSomeScript &= "TnACalendar_setVars('" & strOptionID & "', " & CommonFxn.User.ScreenType & ", " & CommonFxn.User.ContactType & ", " _
                & "  " & IIf(blnMaintainTargetRevisionLog, 1, 0) & ", " & IIf(blnViewCommentLog, 1, 0) & ", " & IIf(blnIsTnAOwner, 1, 0) & "," _
                & "  " & IIf(blnTarget, 1, 0) & ", " & IIf(blnActual, 1, 0) & ", " & IIf(blnActualSys, 1, 0) & ", " & iTnAMinDays & ", " & iTnAMaxDays & ", " _
                & " '" & FrontObject.FixJSText(strTeamCombo) & "', '" & FrontObject.FixJSText(strTeamMemberCombo) & "', '" & FrontObject.FixJSText(strAssoCombo) & "', " _
                & " '" & FrontObject.FixJSText(strDeliveryTargetCaption) & "', '" & Trim(strDeliveryTargetLimit) & "', " _
                & " '" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("EndDt")) & "', " _
                & " " & Format(intTnATypeID, "0") & ", '" & Trim(strPOItemRowID) & "', '" & Trim(strPOTypeID) & "');" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            Dim blnProdTnARow, blnPrintRow, blnProdInfoPrinted, blnPrintProdInfoRow As Boolean
            blnProdInfoPrinted = False
            For iLoop = 0 To dtTnADtl.Rows.Count - 1

                ' -- Print Production Summary -----------------------------------------------------------------------------------------
                blnProdTnARow = InStr("__3__4__", "_" & Format(dtTnADtl.Rows(iLoop).Item("ActivityType"), "0") & "_") > 0
                blnPrintRow = True : blnPrintProdInfoRow = False
                If IsSeparateProdTnA Then
                    If intTnATypeID = 52 And Not blnProdTnARow Then blnPrintRow = False
                    If intTnATypeID <> 52 And blnProdTnARow Then blnPrintRow = False : blnPrintProdInfoRow = True
                End If

                If blnPrintProdInfoRow And Not blnProdInfoPrinted Then
                    ' -- Print Production Summary -----------------------------------
                    blnProdInfoPrinted = dtTnADtl.Select("(ActualDt is null) And (ActivityType in (3,4) )").Length > 0
                    strSomeScript &= "TnACalendar_addItem( 52, '" & Trim(dtTnADtl.Rows(iLoop).Item("TnAID")) & "', " _
                        & " 'Production TnA', '52', " & Val(dtTnADtl.Rows(iLoop).Item("ActivityType")) & ", 0, 0, '', 1, 0, " _
                        & " '" & FrontObject.ComputeDataTableDate(dtTnADtl, "MAX(sysEstimated)", "ActivityType in (3,4)", 0) & "', " _
                        & " '" & FrontObject.ComputeDataTableDate(dtTnADtl, "MAX(EstimatedDt)", "ActivityType in (3,4)", 0) & "', " _
                        & " '" & FrontObject.ComputeDataTableDate(dtTnADtl, "MAX(PlanDt)", "ActivityType in (3,4)", 0) & "', " _
                        & " '" & IIf(blnProdInfoPrinted, "", FrontObject.ComputeDataTableDate(dtTnADtl, "MAX(ActualDt)", "ActivityType in (3,4)", 0)) & "', " _
                        & " '" & FrontObject.ComputeDataTableDate(dtTnADtl, "MIN(StartsysEstimated)", "ActivityType in (3,4)", 0) & "', " _
                        & " '" & FrontObject.ComputeDataTableDate(dtTnADtl, "MIN(StartEstimatedDt)", "ActivityType in (3,4)", 0) & "', " _
                        & " '" & FrontObject.ComputeDataTableDate(dtTnADtl, "MIN(StartActualDt)", "ActivityType in (3,4)", 0) & "', " _
                        & " 0, '', '', '', '', '', '', 0, 0, '', '', 0, 0, 0, 0, 0, 0, 0, 0, 0, '', '', 0, '', " _
                        & " '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', 0, 0, 0, 0, 0,0,'');" & vbNewLine
                    ' ---------------------------------------------------------------
                    blnProdInfoPrinted = True
                End If
                ' ---------------------------------------------------------------------------------------------------------------------

                If Not blnPrintRow Then Continue For
                ' -- Check Test Report Status -----------------------------------
                If Not IsDBNull(dtContextInfo.Rows(0).Item("ExtendedDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(iLoop).Item("TestValidUpto"), dtContextInfo.Rows(0).Item("ExtendedDt"))
                ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("DeliveryDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(iLoop).Item("TestValidUpto"), dtContextInfo.Rows(0).Item("DeliveryDt"))
                ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("ConfirmDelDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(iLoop).Item("TestValidUpto"), dtContextInfo.Rows(0).Item("ConfirmDelDt"))
                ElseIf Not IsDBNull(dtContextInfo.Rows(0).Item("EndDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dtTnADtl.Rows(iLoop).Item("TestValidUpto"), dtContextInfo.Rows(0).Item("EndDt"))
                Else : intTestValid = 0
                End If
                intTestValid = IIf(intTestValid > 0, -1, IIf(intTestValid < 0, 1, 0))
                ' ---------------------------------------------------------------

                ' -- Check Comment Count ----------------------------------------
                If dtTnADtl.Rows(iLoop).Item("CommentCount") > 0 Then
                    intUnreadComment = POFxn.GetCommentStats("41", Trim(dtTnADtl.Rows(iLoop).Item("TnAID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.ForMeOnly)
                Else : intUnreadComment = 0
                End If
                ' ---------------------------------------------------------------

                ' -- Build Production Projection --------------------------------
                If dtTnADtl.Rows(iLoop).Item("ProdCapacity") > 0 Then
                    dProdTimeProjections = (dtContextInfo.Rows(0).Item("SetQty") * dtContextInfo.Rows(0).Item("QtySet")) / dtTnADtl.Rows(iLoop).Item("ProdCapacity")
                Else : dProdTimeProjections = 0
                End If
                ' ---------------------------------------------------------------

                ' -- Get Target Revision Log ------------------------------------
                strTargetRevisionLogString = GetTargetRevisionLog(dtTnADtl.Rows(iLoop).Item("TnAID"))
                ' ---------------------------------------------------------------

                ' -- Get Sub Activity Log ---------------------------------------
                intLastActivityAssoType = 0
                strSubActLogString = GetSubActLog(dtTnADtl.Rows(iLoop).Item("TnAID"), intLastActivityAssoType)
                ' ---------------------------------------------------------------

                ' -- Check User Rights ------------------------------------------
                If CommonFxn.User.ContactType > 0 Then
                    blnIsTeam = Val(dtTnADtl.Rows(iLoop).Item("JointResponsibilityID")) = Val(CommonFxn.User.ContactType)
                    blnIsNextSATeam = dtTnADtl.Rows(iLoop).Item("SubActivityJointResponsibilityID") = CommonFxn.User.ContactType
                    blnIsLastSATeam = intLastActivityAssoType = CommonFxn.User.ContactType
                Else
                    blnIsTeam = InStr(strUserTeam, "|" & dtTnADtl.Rows(iLoop).Item("SubTeamID") & "|") > 0
                    blnIsNextSATeam = blnIsTeam : blnIsLastSATeam = blnIsTeam
                End If
                ' ---------------------------------------------------------------

                ' -- Put Row Data -----------------------------------------------
                strSomeScript &= "TnACalendar_addItem( 0, '" & Trim(dtTnADtl.Rows(iLoop).Item("TnAID")) & "', " _
                    & " '" & FrontObject.FixJSText(dtTnADtl.Rows(iLoop).Item("TnADescr")) & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("ActivityID")) & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("ActivityType")) & ", " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("IsCommonActivity")) & ", " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("ActivityStage")) & ", " _
                    & " '" & FrontObject.FixJSText(dtTnADtl.Rows(iLoop).Item("ActivityStageDescr")) & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("IsSelected")) & ", " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("Resubmit")) & ", " _
                    & " " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("sysEstimated")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("EstimatedDt")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("PlanDt")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("ActualDt")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("StartsysEstimated")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("StartEstimatedDt")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("StartActualDt")) & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("ActivityDays")) & ", " _
                    & " '" & IIf(Not blnMaintainTargetRevisionLog, "", CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("OriginalEstimatedDt"))) & "', " _
                    & " '" & IIf(Not blnMaintainTargetRevisionLog, "", CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("OriginalStartEstimatedDt"))) & "', " _
                    & " '" & FrontObject.FixJSText(Trim(dtTnADtl.Rows(iLoop).Item("IsHoliday"))) & "', " _
                    & " '" & FrontObject.FixJSText(Trim(dtTnADtl.Rows(iLoop).Item("StartIsHoliday"))) & "', " _
                    & " '" & FrontObject.FixJSText(Trim(dtTnADtl.Rows(iLoop).Item("PlanIsHoliday"))) & "', " _
                    & " " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("SubTeamID")) & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("SubTeamMemberID")) & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("JointResponsibilityID")) & ", " _
                    & " '" & FrontObject.FixJSText(Trim(dtTnADtl.Rows(iLoop).Item("Remarks"))) & "', " _
                    & " " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("TestValidUpto")) & "', " & IIf(intTestValid < 0, 0, 1) & ", " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("CheckListCount")) & ", " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("CommentCount")) & ", " & Val(intUnreadComment) & ", " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("EnclCount")) & ", " _
                    & " " _
                    & " " & Format(dtTnADtl.Rows(iLoop).Item("ReqdQty"), "##0.##") & ", " _
                    & " " & Format(dtTnADtl.Rows(iLoop).Item("ProdQty"), "##0.##") & ", " _
                    & " " & Format(dtTnADtl.Rows(iLoop).Item("ProdCapacity"), "##0.##") & ", " _
                    & " " & Format(dProdTimeProjections, "##0.##") & ", " _
                    & " '" & FrontObject.FixJSText(Replace(dtTnADtl.Rows(iLoop).Item("ActivityHistory"), Chr(7), "|")) & "', " _
                    & " '" & FrontObject.FixJSText(dtTnADtl.Rows(iLoop).Item("UnitDs")) & "', " _
                    & " " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("EstimatedDtRevisionReason")) & ", " _
                    & " '" & FrontObject.FixJSText(Trim(dtTnADtl.Rows(iLoop).Item("EstimatedDtRevisionRemarks"))) & "', " _
                    & " " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("ItemType")) & "', " _
                    & " '" & FrontObject.FixJSText(Trim(dtTnADtl.Rows(iLoop).Item("ItemTypeDescr"))) & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("CategoryID")) & "', " _
                    & " '" & FrontObject.FixJSText(dtTnADtl.Rows(iLoop).Item("CategoryDescr")) & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("MaterialID")) & "', " _
                    & " '" & FrontObject.FixJSText(dtTnADtl.Rows(iLoop).Item("MaterialDescr")) & "', " _
                    & " " _
                    & " '" & FrontObject.FixJSText(Trim(dtTnADtl.Rows(iLoop).Item("SubActivityDescr"))) & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("SubActivityID")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("SubActEstimatedDt")) & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("SubActivityNextAction")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("SubActActualDt")) & "', " _
                    & " '" & FrontObject.FixJSText(Trim(dtTnADtl.Rows(iLoop).Item("SubActivityNextActionRemarks"))) & "', " _
                    & " '" & FrontObject.FixJSText(Trim(dtTnADtl.Rows(iLoop).Item("SubActivityNextActionDs"))) & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("SubActivityDeleteLastAction")) & ", " _
                    & " " _
                    & " '" & FrontObject.FixJSText(strTargetRevisionLogString) & "', " _
                    & " '" & FrontObject.FixJSText(strSubActLogString) & "', " _
                    & " '" & FrontObject.FixJSText(dtTnADtl.Rows(iLoop).Item("SubActivityActionString") & "|Pending~0") & "', " _
                    & " " & IIf(blnIsLastSATeam, 1, 0) & ", " & IIf(blnIsNextSATeam, 1, 0) & ", " _
                    & " " & IIf(blnIsTeam, 1, 0) & ", " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("MachineQty")) & ", " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("AssoMachineCount")) & ", " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("AddOn")) & ", " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("AddOnText")) & "' );" & vbNewLine
                ' ---------------------------------------------------------------
            Next
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "TnACalendar_SetIndex(TnACalendar_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
        Private Function GetTargetRevisionLog(ByVal strPOTnAID As String) As String
            Dim intTRLoop As Integer
            Dim strSQL, strTargetRevisionLog As String

            If Not blnMaintainTargetRevisionLog Then Return ""

            ' -- Get Data ---------------------------------------------------
            strSQL = " SELECT tr.pRowID, tr.StartActualDt, tr.StartEstimatedDt, tr.EstimatedDt, tr.recStatus, " & _
                "  tr.ExtnRemarks As AddonRemarks, tr.recUser, ISNULL(um.UserName,'') as recUserName, tr.recDt " & _
                " From POTnATargetRevision tr " & _
                " Left Join userMaster um On um.pUserID = tr.recUser " & _
                " Where tr.POTnAID = '" & Trim(strPOTnAID) & "' "
            strSQL &= " Order by tr.recDt Desc, tr.pRowID Desc "
            Dataset = CommonFxn.GetData(strSQL)
            If Dataset.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            ' -- Build Text String ------------------------------------------
            strTargetRevisionLog = ""
            For intTRLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                strTargetRevisionLog &= IIf(Trim(strTargetRevisionLog) = "", "", "|") _
                    & Dataset.Tables(0).Rows(intTRLoop).Item("pRowID") _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intTRLoop).Item("StartActualDt")) _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intTRLoop).Item("EstimatedDt")) _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intTRLoop).Item("StartEstimatedDt")) _
                    & "~" & Format(Dataset.Tables(0).Rows(intTRLoop).Item("recStatus"), "0") _
                    & "~" & Replace(Dataset.Tables(0).Rows(intTRLoop).Item("AddonRemarks"), "'", "&#39;") _
                    & "~" & Replace(Dataset.Tables(0).Rows(intTRLoop).Item("recUserName"), "'", "&#39;") _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intTRLoop).Item("recDt"))
            Next
            ' ---------------------------------------------------------------

            Return strTargetRevisionLog
        End Function
        Private Function GetSubActLog(ByVal strPOTnAID As String, ByRef intLastActivityAssoType As Int16) As String
            Dim intSALoop As Integer
            Dim strSQL, strSubActLog As String

            ' -- Get Data ---------------------------------------------------
            strSQL = " Select sa.pRowID As SubActRowID, sa.SubActDueID As SubActivityID, " & _
                " ISNULL(uAct.SubDescr,sAct.SubDescr) As SubActivityDescr, ISNULL(uAct.Priviledge,sAct.Priviledge) As AssoTypeID, " & _
                " sa.SubActEstimatedDt, sa.SubActActualDt, sa.Remarks, sa.AddonRemarks, sa.SubActNextDueID, " & _
                " sa.recUser, ISNULL(um.UserName,'') as recUserName, " & _
                " Convert(int,ISNULL(uAsso.AssociateTypeID,'0')) As recUserType, sa.recDt, sAct.Form " & _
                " From POTnASubActDtl sa " & _
                " Inner Join POTnA on POTnA.pRowID = sa.POTnAID " & _
                " Inner Join GenMst gdAct on gdAct.GenID='045' And gdAct.pGenRowID = POTnA.ActivityID " & _
                " Inner Join sysData22 sAct On sAct.GenID='46' And Convert(int, sAct.MainID) = gdAct.numVal3 And sAct.SubID = sa.SubActDueID " & _
                " Left Join userData22 uAct On uAct.GenID=sAct.GenID And uAct.MainID = sAct.MainID And uAct.SubID = sAct.SubID " & _
                " Left Join userMaster um On um.pUserID = sa.recUser " & _
                " Left Join AssoHeader uAsso on uAsso.pRowID = um.fContactID " & _
                " Where sa.POTnAID = '" & Trim(strPOTnAID) & "' "
            If CommonFxn.User.ContactType = 1 Then
                strSQL &= " And (gdAct.numVal5 < 1 Or ISNUMERIC(sAct.Form) = 0 Or Convert(int,sAct.Form) in (1,3) ) "
            ElseIf CommonFxn.User.ContactType = 2 Then
                strSQL &= " And (gdAct.numVal5 < 1 Or ISNUMERIC(sAct.Form) = 0 Or Convert(int,sAct.Form) in (2,3) ) "
            End If
            strSQL &= " Order by sa.recDt Desc, sa.pRowID Desc "
            Dataset = CommonFxn.GetData(strSQL)
            If Dataset.Tables(0).Rows.Count < 1 Then Return ""
            intLastActivityAssoType = Dataset.Tables(0).Rows(0).Item("AssoTypeID")
            ' ---------------------------------------------------------------

            ' -- Build Text String ------------------------------------------
            strSubActLog = ""
            For intSALoop = 0 To Dataset.Tables(0).Rows.Count - 1
                strSubActLog &= IIf(Trim(strSubActLog) = "", "", "|") _
                    & Dataset.Tables(0).Rows(intSALoop).Item("SubActRowID") _
                    & "~" & Replace(Dataset.Tables(0).Rows(intSALoop).Item("SubActivityDescr"), "'", "&#39;") _
                    & "~" & Dataset.Tables(0).Rows(intSALoop).Item("SubActivityID") _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intSALoop).Item("SubActEstimatedDt")) _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intSALoop).Item("SubActActualDt")) _
                    & "~"
                'If CommonFxn.User.ContactType <> 2 Or Dataset.Tables(0).Rows(intSALoop).Item("recUserType") <> 1 Then
                '    '    If CommonFxn.User.ContactType <> 2 Or Val(Mid(Dataset.Tables(0).Rows(intSALoop).Item("SubActNextDueID"), 2, 1)) <> 7 Then
                strSubActLog &= Replace(Dataset.Tables(0).Rows(intSALoop).Item("Remarks"), "'", "&#39;")
                'End If
                strSubActLog &= "~" & Replace(Dataset.Tables(0).Rows(intSALoop).Item("recUserName"), "'", "&#39;") _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intSALoop).Item("recDt")) _
                    & "~" & Replace(Dataset.Tables(0).Rows(intSALoop).Item("AddonRemarks"), "'", "&#39;")
            Next
            ' ---------------------------------------------------------------

            Return strSubActLog
        End Function
        Private Function GetProdTnADateRange(ByVal sFld As String) As String
            Dim strValue, strValue2 As String
            Dim objSome As Object

            objSome = dtTnADtl.Compute("MIN(" & sFld & ")", "(ActivityType in (3,4))")
            strValue = CommonFxn.DateCheck.DateToString(objSome)

            objSome = dtTnADtl.Compute("Max(" & sFld & ")", "(ActivityType in (3,4))")
            strValue2 = CommonFxn.DateCheck.DateToString(objSome)

            If Trim(strValue) <> "" And Trim(strValue2) <> "" And Trim(strValue) <> Trim(strValue2) Then
                strValue &= "<br />" & strValue2
            End If
            Return strValue
        End Function
#End Region

#Region " Page Methods "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function CheckIfHoliday(ByVal strDate As String, ByVal intDirection As Integer) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            Return FrontObject.IsHoliday(strDate, 0)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetComments() As String
            GetComments = Chr(34) & "Buyer PO No. - " & Replace(Trim(dtContextInfo.Rows(0).Item("BuyerPONo")), "'", "&#039;") _
                & "; " & "Temp PO No. - " & FrontObject.removeZeros(dtContextInfo.Rows(0).Item("POID"), 3) _
                & "; " & "Customer - " & Replace(Trim(dtContextInfo.Rows(0).Item("CustomerName")), "'", "&#39;") _
                & "; " & "Vendor - " & Replace(Trim(dtContextInfo.Rows(0).Item("VendorName")), "'", "&#39;") _
                & "; " & "SKU - " & FrontObject.removeZeros(dtContextInfo.Rows(0).Item("ItemNo"), 2) _
                & "; " & "Customer Item Description - " & Replace(Replace(Replace(Replace(dtContextInfo.Rows(0).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "") _
                & "; " & "Customer Ref. - " & Replace(Replace(Replace(Trim(dtContextInfo.Rows(0).Item("CustomerItemRef")), "'", "&#039;"), "\", ""), Chr(34), "") _
                & "; " & "Vendor Ref. - " & Replace(Replace(Replace(Trim(dtContextInfo.Rows(0).Item("VendorItemRef")), "'", "&#039;"), "\", ""), Chr(34), "") _
                & "; " & "Activity - " & Chr(34) & " + ActivityDescr;"
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim i As Integer
            Dim strQry, strNewRowID As String
            Dim blnHdrDirty, blnDtlDirty, blnIsHoliday, blnProdTnARow, blnPrintRow As Boolean
            Dim blnCanActual As Boolean

            ' -- Get Values to Data Table ----------------------------
            If Trim(dtContextInfo.Rows(0).Item("TnARemarks")) <> Trim(Request("txtTnARemarks")) Then
                dtContextInfo.Rows(0).Item("TnARemarks") = Trim(Request("txtTnARemarks"))
                blnHdrDirty = True
            End If

            blnDtlDirty = GetTnAInsepRoute()
            ' --------------------------------------------------------

            ' -- Server-side Validations -----------------------------
            blnIsHoliday = False
            For i = 0 To dtTnADtl.Rows.Count - 1

                blnProdTnARow = InStr("__3__4__", "_" & Format(dtTnADtl.Rows(i).Item("ActivityType"), "0") & "_") > 0
                blnPrintRow = Not IsSeparateProdTnA Or (intTnATypeID = 52 And blnProdTnARow) Or (intTnATypeID <> 52 And Not blnProdTnARow)

                If blnPrintRow Then
                    ' End Date
                    dtTnADtl.Rows(i).Item("IsHoliday") = FrontObject.IsHoliday(dtTnADtl.Rows(i).Item("EstimatedDt"), 0)
                    If Trim(dtTnADtl.Rows(i).Item("IsHoliday")) <> "" And Not blnCanPlanOnHoliday Then
                        blnIsHoliday = True
                        dtTnADtl.Rows(i).Item("IsHoliday") = CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("EstimatedDt")) & " is " & dtTnADtl.Rows(i).Item("IsHoliday")
                        dtTnADtl.Rows(i).Item("EstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(i).Item("EstimatedDt"), -1)
                    End If

                    'Start Date
                    If InStr("__2__3__", "_" & Format(dtTnADtl.Rows(i).Item("ActivityType"), "0") & "_") > 0 Or Trim(dtTnADtl.Rows(i).Item("ActivityID")) = "" Then
                        dtTnADtl.Rows(i).Item("StartIsHoliday") = FrontObject.IsHoliday(dtTnADtl.Rows(i).Item("StartEstimatedDt"), 0)
                        If Trim(dtTnADtl.Rows(i).Item("StartIsHoliday")) <> "" And Not blnCanPlanOnHoliday Then
                            blnIsHoliday = True
                            dtTnADtl.Rows(i).Item("StartIsHoliday") = CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartEstimatedDt")) & " is " & dtTnADtl.Rows(i).Item("StartIsHoliday")
                            dtTnADtl.Rows(i).Item("StartEstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(i).Item("StartEstimatedDt"), -1)
                        End If
                    Else
                        dtTnADtl.Rows(i).Item("StartEstimatedDt") = dtTnADtl.Rows(i).Item("EstimatedDt")
                    End If
                End If
            Next
            If blnIsHoliday And Not blnCanPlanOnHoliday Then
                ErrorCode2Msg("Some Activity Targets, being a holiday, have been revised.  Please review & update")
                Exit Sub
            End If
            ' --------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to the Database")
                Exit Sub
            End If

            ' -- Save TnA Details ------------------------------------
            If blnDtlDirty Or intMode = 1 Then
                For i = 0 To dtTnADtl.Rows.Count - 1
                    If dtTnADtl.Rows(i).Item("recDirty") = 1 Or intMode = 1 Then
                        If dtTnADtl.Rows(i).Item("IsSelected") > 0 Then
                            If dtTnADtl.Rows(i).Item("TnAID") = "" Then
                                strNewRowID = CommonFxn.GenerateNewID("PoTnA")

                                If InStr("__5__6__7__8__", "_" & Format(Val(dtTnADtl.Rows(i).Item("ActivityType")), "0") & "_") > 0 Then
                                    dtTnADtl.Rows(i)("SubActivityID") = POFxn.GetFirstSubActivity(Trim(dtTnADtl.Rows(i).Item("ActivityID")), Val(dtContextInfo.Rows(0).Item("POType")))
                                End If

                                strQry = " INSERT INTO POTNA (pRowID, LocID, PoItemDtlRowID, ItemType, MaterialID, ActivityID, NotRqd, " & _
                                    " StartEstimatedDt, EstimatedDt, StartActualDt, ActualDt, SubTeamID, JointResponsibilityID, StartsysEstimated, sysEstimated," & _
                                    " PlanDt, SubTeamMemberID, ReqdQty, ProdCapacity, MachineQty, Remarks, SubActDueID, SubActEstimatedDt, EdiDt, " & _
                                    " recEnable, recDirty, recUser, AddOnText) " & _
                                    " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & Trim(strPOItemRowID) & "', " & _
                                    " " & IIf(Trim(dtTnADtl.Rows(i).Item("ItemType")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("ItemType")) & "'") & ", " & _
                                    " " & IIf(Trim(dtTnADtl.Rows(i).Item("MaterialID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("MaterialID")) & "'") & ", " & _
                                    " " & IIf(Trim(dtTnADtl.Rows(i).Item("ActivityID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("ActivityID")) & "'") & ", " & _
                                    " " & dtTnADtl.Rows(i).Item("NotRqd") & ", " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartEstimatedDt"))) & ", " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("EstimatedDt"))) & ", " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartActualDt"))) & ", " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ActualDt"))) & ", " & _
                                    " '" & dtTnADtl.Rows(i).Item("SubTeamID") & "', " & _
                                    " '" & Format(dtTnADtl.Rows(i).Item("JointResponsibilityID"), "00") & "' , " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartEstimatedDt"))) & ", " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("EstimatedDt"))) & ", " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("PlanDt"))) & ", " & _
                                    " " & IIf(Trim(dtTnADtl.Rows(i).Item("SubTeamMemberID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("SubTeamMemberID")) & "'") & ", " & _
                                    " " & dtTnADtl.Rows(i).Item("ReqdQty") & ", " & _
                                    " " & dtTnADtl.Rows(i).Item("ProdCapacity") & ", " & _
                                    " " & dtTnADtl.Rows(i).Item("MachineQty") & ", " & _
                                    " '" & Replace(dtTnADtl.Rows(i).Item("Remarks"), "'", "''") & "', " & _
                                    " " & IIf(Trim(dtTnADtl.Rows(i).Item("SubActivityID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("SubActivityID")) & "'") & ", " & _
                                    " getdate(), " & _
                                    " " & IIf(Val(dtTnADtl.Rows(i).Item("ActualDtDirty")) = 1, "getDate()", "NULL") & "," & _
                                    " 1, 1, '" & CommonFxn.User.ID & "', '" & Replace(dtTnADtl.Rows(i).Item("AddOnText"), "'", "''") & "' ) "
                                If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Updation", "POTnA") < 0 Then
                                    ErrorCode2Msg("Could not insert the Activity Calendar")
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    Exit Sub
                                End If
                                If Val(dtTnADtl.Rows(i).Item("ActivityType")) = 3 Then
                                    UpdateItemCostsheet(dtContextInfo.Rows(0).Item("ItemID"), dtTnADtl.Rows(i).Item("ActivityID"), dtTnADtl.Rows(i).Item("ProdCapacity"))
                                End If
                            Else

                                SaveTargetRevisionLog(dtTnADtl.Rows(i))

                                If InStr("__5__6__7__8__", "_" & Format(Val(dtTnADtl.Rows(i).Item("ActivityType")), "0") & "_") > 0 Then
                                    If Val(Mid(dtTnADtl.Rows(i).Item("SubActivityNextAction"), 2, 1)) > 0 Then
                                        SaveThisNGetNextSubActivity(dtTnADtl.Rows(i), Val(dtContextInfo.Rows(0).Item("POType")))
                                    ElseIf dtTnADtl.Rows(i).Item("SubActivityDeleteLastAction") > 0 Then
                                        DeleteLastSubActivity(dtTnADtl.Rows(i))
                                    End If
                                End If

                                strQry = " Update POTnA set " & _
                                    " StartEstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartEstimatedDt"))) & ", " & _
                                    " EstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("EstimatedDt"))) & ", "

                                blnCanActual = IIf(Trim(dtTnADtl.Rows(i).Item("ActivityID")).Substring(0, 3) = "SYS", blnActualSys, blnActual) '' AndAlso InStr("__5__6__7__8__", "_" & Format(Val(dtTnADtl.Rows(i).Item("ActivityType")), "0") & "_") < 1 ' AndAlso iMyActivity > 0 AndAlso recType = 0
                                If blnCanActual Then
                                    strQry &= " StartActualDt = " & IIf(Val(dtTnADtl.Rows(i).Item("Resubmit")) > 0, "null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartActualDt")))) & ", "
                                    strQry &= " ActualDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ActualDt"))) & ", "
                                End If

                                strQry &= " ActivityID = " & IIf(Trim(dtTnADtl.Rows(i).Item("ActivityID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("ActivityID")) & "'") & ", " & _
                                  " NotRqd = " & dtTnADtl.Rows(i).Item("NotRqd") & ", " & _
                                  " ReqdQty = " & dtTnADtl.Rows(i).Item("ReqdQty") & ", " & _
                                  " ProdCapacity = " & dtTnADtl.Rows(i).Item("ProdCapacity") & ", " & _
                                  " MachineQty = " & dtTnADtl.Rows(i).Item("MachineQty") & ", " & _
                                  " Remarks = '" & Replace(dtTnADtl.Rows(i).Item("Remarks"), "'", "''") & "', " & _
                                  " SubTeamID = '" & dtTnADtl.Rows(i).Item("SubTeamID") & "', " & _
                                  " JointResponsibilityID = '" & Format(dtTnADtl.Rows(i).Item("JointResponsibilityID"), "00") & "' , " & _
                                  " PlanDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("PlanDt"))) & ", " & _
                                  " SubTeamMemberID = " & IIf(Trim(dtTnADtl.Rows(i).Item("SubTeamMemberID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("SubTeamMemberID")) & "'") & ", " & _
                                  " SubActDueID = " & IIf(Trim(dtTnADtl.Rows(i).Item("SubActivityID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("SubActivityID")) & "'") & ", " & _
                                  " SubActEstimatedDt = " & IIf(Not IsDBNull(dtTnADtl.Rows(i).Item("SubActEstimatedDt")), CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("SubActEstimatedDt"))), "SubActEstimatedDt") & ", " & _
                                  " AddOnText = '" & Replace(dtTnADtl.Rows(i).Item("AddOnText"), "'", "''") & "', " & _
                                  " ediDt = " & IIf(Val(dtTnADtl.Rows(i).Item("ActualDtDirty")) = 1, "getDate()", "ediDt") & ", " & _
                                  " recDirty = 1, recEnable = 1, recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
                                  " Where pRowID = '" & dtTnADtl.Rows(i).Item("TnAID") & "' "
                                If CommonFxn.ExecuteQuery(strQry, dtTnADtl.Rows(i).Item("TnAID"), "Updation", "POTnA") < 0 Then
                                    ErrorCode2Msg("Could not update the Activity Calendar")
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    Exit Sub
                                End If
                                If Val(dtTnADtl.Rows(i).Item("ActivityType")) = 3 Then
                                    UpdateItemCostsheet(dtContextInfo.Rows(0).Item("ItemID"), dtTnADtl.Rows(i).Item("ActivityID"), dtTnADtl.Rows(i).Item("ProdCapacity"))
                                End If
                                If Val(dtTnADtl.Rows(i).Item("IsCommonActivity")) > 0 Then
                                    POFxn.UpdateCommonActivityDates(dtContextInfo.Rows(0), dtTnADtl.Rows(i))
                                End If
                            End If
                        ElseIf Val(dtTnADtl.Rows(i).Item("Applicable")) > 0 Then
                            If dtTnADtl.Rows(i).Item("TnAID") <> "" Then
                                ' Do not delete if Inspection Generated
                                If dtTnADtl.Rows(i).Item("ActivityID").ToString().Substring(0, 3).ToUpper() = "SYS" Then
                                    strQry = "Select QRHdr.pRowID From POTnA " & _
                                        " Inner Join POItemDtl dtl On dtl.pRowID = POTnA.POItemDtlRowID " & _
                                        " Inner Join QRPOItemDtl QDtl On QDtl.POItemDtlRowID = dtl.pRowID " & _
                                        " Inner Join QRFeedBackHdr QRHdr On QRHdr.pRowID = QDtl.QRHdrID And QRHdr.ActivityID = POTnA.ActivityID " & _
                                        " Where POTnA.pRowID = '" & dtTnADtl.Rows(i).Item("TnaID") & "'"
                                    Dim dsTemp = CommonFxn.GetData(strQry)
                                    If Not dsTemp Is Nothing AndAlso dsTemp.Tables.Count > 0 AndAlso dsTemp.Tables(0).Rows.Count > 0 Then
                                        Continue For
                                    End If
                                End If
                                ' Delete Commonets 
                                If Not POFxn.DeleteComment("41", dtTnADtl.Rows(i).Item("TnAID")) Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity's Comments")
                                    Exit Sub
                                End If
                                ' Delete Enclosures 
                                If Not POFxn.DeleteEnclosures("41", dtTnADtl.Rows(i).Item("TnAID")) Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity's Enclosures ")
                                    Exit Sub
                                End If
                                ' Delete CheckList 
                                strQry = " Delete POTnACheckList Where POTnAID = '" & dtTnADtl.Rows(i).Item("TnaID") & "'"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity Calendar CheckList")
                                    Exit Sub
                                End If

                                ' Delete Target Revision Log 
                                strQry = " Delete POTnATargetRevision Where POTnAID = '" & dtTnADtl.Rows(i).Item("TnAID") & "'"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity Target Revision Log")
                                    Exit Sub
                                End If

                                ' Delete Sub Activity Log
                                strQry = " Delete POTnASubActDtl Where POTnAID = '" & dtTnADtl.Rows(i).Item("TnAID") & "'"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity Calendar Log")
                                    Exit Sub
                                End If

                                ' Delete PO TnA Testing
                                strQry = " Delete POTnATesting Where POTnARowID = '" & dtTnADtl.Rows(i).Item("TnAID") & "'"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity Calendar Log")
                                    Exit Sub
                                End If

                                ' Delete PO TnA Alert Comment
                                strQry = " Delete TnAPendingTempRemarks Where TnAPendingTempID in (select pRowID from TnAAlertTempDtl where TnAID= '" & dtTnADtl.Rows(i).Item("TnAID") & "')"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete PO TnA Alert Comment")
                                    Exit Sub
                                End If

                                ' Delete PO TnA Alert Temp
                                strQry = " Delete TnAAlertTempDtl Where TnaID = '" & dtTnADtl.Rows(i).Item("TnAID") & "'"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete PO TnA Alert Temp")
                                    Exit Sub
                                End If

                                strQry = " Delete POTnA Where pRowID = '" & dtTnADtl.Rows(i).Item("TnaID") & "'"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity Calendar")
                                    Exit Sub
                                End If
                            End If
                        End If
                    End If
                Next
            End If

            If blnHdrDirty Or blnDtlDirty Or intMode = 1 Then
                If Not UpdatePOItemDtl() Then
                    ErrorCode2Msg("Could not Update Delivery Target or Remarks!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' --------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            intRefreshParent = 1
            ErrorCode2Msg("")
            LoadData()
        End Sub
        Private Function UpdateItemCostsheet(ByVal strItemID As String, ByVal strProcessID As String, ByVal dblProdCapacity As Double) As Boolean
            Dim strSQL, strNewRowID As String
            Dim ds0 As DataSet

            If Trim(strProcessID) = "" Or dblProdCapacity <= 0 Then Return True

            ' -- Check if Process Record Exist -----------------------
            strSQL = " Select pRowID, numVal1 From ItemCostsheet " & _
                " Where ComponentType = 2 And ItemID = '" & Trim(strItemID) & "' And ComponentID = '" & Trim(strProcessID) & "' "
            ds0 = CommonFxn.GetData(strSQL)
            ' --------------------------------------------------------

            ' -- Insert Or Update Process Details --------------------
            If ds0.Tables(0).Rows.Count < 1 Then
                strNewRowID = CommonFxn.GenerateNewID("ItemCostsheet")
                strSQL = "Insert into ItemCostsheet (pRowID, LocID, ItemID, ComponentType, SeqNo, " & _
                    " MaterialID, ComponentID, ColorID, MaterialWidth, AddOnInfo, ComponentFormula, " & _
                    " ComponentValueModified, Rate, Consumption, ComponentValue, numVal1, " & _
                    " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                    " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strItemID & "', 2, 0, Null, '" & Trim(strProcessID) & "', " & _
                    " Null, 0, '', 0, 0, 0, 0, 0, " & dblProdCapacity & ", " & _
                    " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
            ElseIf ds0.Tables(0).Rows(0).Item("numVal1") <> dblProdCapacity Then
                strSQL = "Update ItemCostsheet set" & " numVal1 = " & dblProdCapacity & ", " & _
                    " recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                    " Where pRowID = '" & Trim(ds0.Tables(0).Rows(0).Item("pRowID")) & "' "
                If CommonFxn.ExecuteQuery(strSQL) < 0 Then Return False
            End If
            ' --------------------------------------------------------
            Return True
        End Function
        Private Function UpdatePOItemDtl() As Boolean
            Dim strQry As String

            strQry = "SELECT Max(POTnA.EstimatedDt) as EndDt FROM POTnA " & _
                " INNER Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = POTnA.ActivityID " & _
                " WHERE POTnA.POItemDtlRowID = '" & Trim(strPOItemRowID) & "' AND ISNULL(gd.numVal6,0) < 5 And POTnA.recEnable = 1 "
            Dataset = CommonFxn.GetData(strQry)

            strQry = " Update POItemDtl set TnARemarks = '" & Replace(dtContextInfo.Rows(0).Item("TnARemarks"), "'", "''") & "', recDt = getDate() "
            If Dataset.Tables(0).Rows.Count > 0 Then
                strQry &= ", EndDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(0).Item("EndDt"))) & " "
            End If
            strQry &= " Where pRowID = '" & Trim(strPOItemRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            POFxn.UpdatePOItemProductionQty(strPOItemRowID)
            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

        Public Function SaveTargetRevisionLog(ByVal drTnA As DataRow) As Boolean
            Dim strStartActualDt, strEstimatedDt, strStartEstimatedDt As String
            If Not blnMaintainTargetRevisionLog Then Return True
            ' -- Save Target Revision Log -----------------------
            strEstimatedDt = "" : strStartEstimatedDt = "" : strStartActualDt = ""
            If Val(drTnA.Item("EstimatedDtRevisionReason")) > 0 OrElse Trim(drTnA.Item("EstimatedDtRevisionRemarks")) <> "" Then
                If CommonFxn.DateCheck.GetDatesDifference(drTnA.Item("EstimatedDt"), drTnA.Item("OriginalEstimatedDt")) <> 0 Then
                    strEstimatedDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("OriginalEstimatedDt")))
                End If

                If InStr("__2__3__", "_" & Format(Val(drTnA.Item("ActivityType")), "0") & "_") > 0 Then
                    If CommonFxn.DateCheck.GetDatesDifference(drTnA.Item("StartEstimatedDt"), drTnA.Item("OriginalStartEstimatedDt")) <> 0 Then
                        strStartEstimatedDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("OriginalStartEstimatedDt")))
                    End If
                End If

                If Not SaveTargetRevisionLog2DB(Trim(drTnA.Item("TnAID")), strStartActualDt, strEstimatedDt, strStartEstimatedDt, Val(drTnA.Item("EstimatedDtRevisionReason")), Trim(drTnA.Item("EstimatedDtRevisionRemarks"))) Then
                    ErrorCode2Msg("Could not insert the Activity Calendar Target Revision Log")
                    Return False
                End If

            End If
            ' ---------------------------------------------------

            ' -- Save Resubmission Log --------------------------
            strEstimatedDt = "" : strStartEstimatedDt = "" : strStartActualDt = ""
            If InStr("__2__3__", "_" & Format(Val(drTnA.Item("ActivityType")), "0") & "_") > 0 AndAlso Val(drTnA.Item("Resubmit")) > 0 Then
                strStartActualDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("StartActualDt")))
                If Not SaveTargetRevisionLog2DB(Trim(drTnA.Item("TnAID")), strStartActualDt, strEstimatedDt, strStartEstimatedDt, 1, "") Then
                    ErrorCode2Msg("Could not insert the Activity Calendar Target Revision Log")
                    Return False
                End If
            End If
            ' ---------------------------------------------------
            Return True
        End Function
        Public Function SaveTargetRevisionLog2DB(ByVal strPOTnAID As String, ByVal strStartActualDt As String, ByVal strEstimatedDt As String, ByVal strStartEstimatedDt As String, ByVal iRejected As Integer, ByVal strReason As String) As Boolean
            Dim strTRQry, strTRNewRowID As String

            If Trim(strStartActualDt) = "" AndAlso Trim(strEstimatedDt) = "" AndAlso Trim(strStartEstimatedDt) = "" Then Return True
            ' -- Save Target Revision Log -----------------------
            strTRNewRowID = CommonFxn.GenerateNewID("POTnATargetRevision")
            strTRQry = " Insert into POTnATargetRevision (pRowID, LocID, POTnAID, " & _
                "       StartEstimatedDt, EstimatedDt, StartActualDt, recStatus, ExtnRemarks, recEnable, recDirty, recUser) " & _
                " Values( '" & strTRNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(strPOTnAID) & "', " & _
                    " " & IIf(Trim(strStartEstimatedDt) = "", "null", Trim(strStartEstimatedDt)) & ", " & _
                    " " & IIf(Trim(strEstimatedDt) = "", "null", Trim(strEstimatedDt)) & ", " & _
                    " " & IIf(Trim(strStartActualDt) = "", "null", Trim(strStartActualDt)) & ", " & _
                    " " & iRejected & ", '" & Replace(Trim(strReason), "'", "''") & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(strTRQry) < 0 Then
                ErrorCode2Msg("Could not insert the Activity Calendar Target Revision Log")
                Return False
            End If
            ' ---------------------------------------------------

            Return True
        End Function
        Public Function SaveThisNGetNextSubActivity(ByVal drTnA As DataRow, ByVal iPOType As Integer) As Boolean
            Dim intAddDays As Integer
            Dim strSAQry, strSANewRowID As String

            ' -- Save Sub Activity Log --------------------------
            strSANewRowID = CommonFxn.GenerateNewID("POTnASubActDtl")
            strSAQry = " Insert into POTnASubActDtl (pRowID, LocID, POTnAID, SubActDueID, " & _
                " SubActEstimatedDt, SubActActualDt, Remarks, AddonRemarks, SubActNextDueID, " & _
                " recEnable, recDirty, recUser) " & _
                " Values( '" & strSANewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(drTnA.Item("TnAID")) & "', '" & Trim(drTnA.Item("SubActivityID")) & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("SubActEstimatedDt"))) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("SubActActualDt"))) & ", " & _
                    " '" & Replace(drTnA.Item("SubActivityNextActionRemarks"), "'", "''") & "', " & _
                    " '" & Replace(drTnA.Item("SubActivityNextActionDs"), "'", "''") & "', " & _
                    " '" & Trim(drTnA.Item("SubActivityNextAction")) & "', 1, 1, '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(strSAQry) < 0 Then
                ErrorCode2Msg("Could not insert the Activity Calendar Sub Activity Log")
                Return False
            End If
            ' ---------------------------------------------------

            ' -- Set Next Sub Activity --------------------------
            If Val(drTnA.Item("SubActivityNextAction")) = 99 Then
                drTnA.Item("SubActivityID") = ""
                drTnA.Item("SubActEstimatedDt") = drTnA.Item("NullDt")
                drTnA.Item("ActualDt") = drTnA.Item("SubActActualDt")
            Else
                intAddDays = Val(FrontObject.RetrieveInfo("sysData22", "GenID='46' And Convert(int, MainID) = " & Val(drTnA.Item("ActivityType")) & " And SubID = '" & Trim(drTnA.Item("SubActivityNextAction")) & "'", "Str(NumVal2)"))
                drTnA.Item("SubActivityID") = drTnA.Item("SubActivityNextAction")
                drTnA.Item("SubActEstimatedDt") = drTnA.Item("SubActActualDt").AddDays(intAddDays)
            End If
            ' ---------------------------------------------------

            Return True
        End Function
        Public Function DeleteLastSubActivity(ByVal drTnA As DataRow) As Boolean
            Dim strSAQry As String

            ' -- Get Last Activity Log --------------------------
            strSAQry = " Select pRowID, SubActDueID, SubActEstimatedDt " & _
                " From POTnASubActDtl " & _
                " Where POTnAID = '" & Trim(drTnA.Item("TnAID")) & "' " & _
                " Order by recDt Desc, pRowID Desc "
            Dataset = CommonFxn.GetData(strSAQry)
            If Dataset.Tables(0).Rows.Count < 1 Then Return False
            ' ---------------------------------------------------

            ' -- Delete Last Sub Activity -----------------------
            strSAQry = " Delete POTnASubActDtl Where POTnAID = '" & Trim(drTnA.Item("TnAID")) & "' " & _
                " And pRowID = '" & Trim(Dataset.Tables(0).Rows(0).Item("pRowID")) & "' "
            If CommonFxn.ExecuteQuery(strSAQry) < 0 Then
                ErrorCode2Msg("Could not delete the Activity Calendar Sub Activity Log")
                Return False
            End If
            ' ---------------------------------------------------

            ' -- Set Last Sub Activity --------------------------
            drTnA.Item("SubActivityID") = Dataset.Tables(0).Rows(0).Item("SubActDueID")
            drTnA.Item("SubActEstimatedDt") = Dataset.Tables(0).Rows(0).Item("SubActEstimatedDt")
            drTnA.Item("ActualDt") = drTnA.Item("NullDt")
            ' ---------------------------------------------------

            Return True
        End Function

#Region " Get Data "
        Private Function GetTnAInsepRoute() As Boolean
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim i, iVal As Integer
            Dim blnDtlDirty, blnCanActual, blnActualDtDirty As Boolean
            Dim dtObj As Object

            'Updating the DataTable
            strTemp = Trim(Request("hdTnACalendar_Save"))
            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")
            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "|")
                If arrVal.Length < 37 Then ReDim Preserve arrVal(36)
                If Trim(arrVal(2)) <> "" Or Trim(arrVal(17)) <> "" Then
                    'dr = dtTnADtl.Select("TnAID = '" & arrval(3) & "'")
                    dr = dtTnADtl.Select("ActivityID = '" & Trim(arrVal(3)) & "' And MaterialID = '" & Trim(arrVal(16)) & "'")
                    If dr.Length = 0 Then
                        Ndr = dtTnADtl.NewRow()

                        ' TnaID & Include
                        Ndr("TnAID") = ""
                        Ndr("Applicable") = 1
                        Ndr("IsSelected") = Val(arrVal(1))

                        'Activity
                        Ndr("TnADescr") = Trim(arrVal(2))
                        Ndr("ActivityID") = Trim(arrVal(3))
                        Ndr("ActivityType") = Val(arrVal(4))
                        Ndr("IsCommonActivity") = Val(arrVal(35))
                        Ndr("Remarks") = Trim(arrVal(5))

                        ' Dates
                        Ndr("sysEstimated") = System.DBNull.Value
                        Ndr("StartsysEstimated") = System.DBNull.Value

                        Ndr("EstimatedDt") = CommonFxn.DateCheck.GetStringToDate(arrVal(6))
                        Ndr("StartEstimatedDt") = CommonFxn.DateCheck.GetStringToDate(arrVal(7))
                        Ndr("IsEstimatedDtDirty") = 0

                        Ndr("ActualDt") = CommonFxn.DateCheck.GetStringToDate(arrVal(8))
                        Ndr("StartActualDt") = CommonFxn.DateCheck.GetStringToDate(arrVal(9))
                        Ndr("IsActualDtDirty") = 0
                        Ndr("ActualDtDirty") = IIf(String.IsNullOrEmpty(Trim(arrVal(8))), 0, 1)

                        'Responsibility
                        Ndr("SubTeamID") = Trim(arrVal(10))
                        Ndr("JointResponsibilityID") = Val(arrVal(11))

                        'Item Material(6)
                        Ndr("ItemType") = Trim(arrVal(12))
                        Ndr("ItemTypeDescr") = Trim(arrVal(13))
                        Ndr("CategoryID") = Trim(arrVal(14))
                        Ndr("CategoryDescr") = Trim(arrVal(15))
                        Ndr("MaterialID") = Trim(arrVal(16))
                        Ndr("MaterialDescr") = Trim(arrVal(17))

                        'Qty
                        Ndr("ReqdQty") = Val(arrVal(18))
                        Ndr("ProdCapacity") = Val(arrVal(19))
                        Ndr("MachineQty") = Val(arrVal(36))

                        'Remarks & Holiday
                        Ndr("IsHoliday") = Trim(arrVal(20))
                        Ndr("StartIsHoliday") = Trim(arrVal(21))
                        Ndr("PlanDt") = CommonFxn.DateCheck.GetStringToDate(arrVal(22))
                        Ndr("PlanIsHoliday") = Trim(arrVal(23))
                        Ndr("SubTeamMemberID") = Trim(arrVal(24))

                        'Revision
                        Ndr("EstimatedDtRevisionReason") = 0
                        Ndr("EstimatedDtRevisionRemarks") = ""

                        'Sub Activity
                        Ndr("SubActivityID") = ""
                        Ndr("SubActivityDescr") = ""
                        Ndr("SubActivityJointResponsibilityID") = 0
                        Ndr("SubActivityActionString") = ""
                        Ndr("SubActivityNextAction") = ""
                        Ndr("SubActivityNextActionDs") = ""
                        Ndr("SubActivityNextActionRemarks") = ""
                        Ndr("SubActivityDeleteLastAction") = 0
                        Ndr("Resubmit") = 0

                        'Other
                        Ndr("ActivityStage") = 0
                        Ndr("ActivityStageDescr") = ""
                        Ndr("ActivityDays") = 0
                        Ndr("STDescr") = ""
                        Ndr("NotRqd") = 0
                        Ndr("ProdQty") = 0
                        Ndr("CommentCount") = 0
                        Ndr("CheckListCount") = 0
                        Ndr("EnclCount") = 0
                        Ndr("recDirty") = 1
                        Ndr("ActivityHistory") = ""
                        Ndr("UnitDs") = ""
                        Ndr("AddOnText") = ""
                        dtTnADtl.Rows.Add(Ndr)
                        blnDtlDirty = True

                    Else
                        blnActualDtDirty = False
                        ' Chack If EstimatedDt Or ActualDt is Change

                        'TnA Id & Include
                        dr(0).Item("TnAID") = Trim(arrVal(0))
                        dr(0).Item("IsSelected") = Val(arrVal(1))

                        'Activity
                        dr(0).Item("Remarks") = Trim(arrVal(5))

                        ' Estimated Dates
                        iVal = 0
                        dtObj = CommonFxn.DateCheck.GetStringToDate(arrVal(6))
                        If CommonFxn.DateCheck.DateToString(dr(0).Item("EstimatedDt")) <> CommonFxn.DateCheck.DateToString(dtObj) Then iVal = 1
                        dr(0).Item("EstimatedDt") = dtObj

                        dtObj = CommonFxn.DateCheck.GetStringToDate(arrVal(7))
                        If iVal < 1 AndAlso InStr("__2__3__", "_" & Format(Val(dr(0).Item("ActivityType")), "0") & "_") > 0 _
                            AndAlso CommonFxn.DateCheck.DateToString(dr(0).Item("StartEstimatedDt")) <> CommonFxn.DateCheck.DateToString(dtObj) Then iVal = 1
                        dr(0).Item("StartEstimatedDt") = dtObj

                        dtObj = CommonFxn.DateCheck.GetStringToDate(arrVal(22))
                        If iVal < 1 AndAlso CommonFxn.DateCheck.DateToString(dr(0).Item("PlanDt")) <> CommonFxn.DateCheck.DateToString(dtObj) Then iVal = 1
                        dr(0).Item("PlanDt") = dtObj

                        dr(0).Item("IsEstimatedDtDirty") = iVal


                        ' Actual Dates
                        iVal = 0
                        blnCanActual = IIf(Trim(dr(0).Item("ActivityID")).Substring(0, 3) = "SYS", blnActualSys, blnActual) AndAlso InStr("__5__6__7__8__", "_" & Format(Val(dr(0).Item("ActivityType")), "0") & "_") < 1
                        If blnCanActual Then
                            dtObj = CommonFxn.DateCheck.GetStringToDate(arrVal(8))
                            If CommonFxn.DateCheck.DateToString(dr(0).Item("ActualDt")) <> CommonFxn.DateCheck.DateToString(dtObj) Then iVal = 1
                            dr(0).Item("ActualDt") = dtObj
                            'blnActualDtDirty = FrontObject.SetValueToDataRow(dr(0), "ActualDt", arrVal(8), blnActualDtDirty, "D")
                            'dr(0).Item("ActualDtDirty") = IIf(blnActualDtDirty, 1, 0)
                            dr(0).Item("ActualDtDirty") = iVal

                            dtObj = CommonFxn.DateCheck.GetStringToDate(arrVal(9))
                            If iVal < 1 AndAlso InStr("__2__3__", "_" & Format(Val(dr(0).Item("ActivityType")), "0") & "_") > 0 _
                                AndAlso CommonFxn.DateCheck.DateToString(dr(0).Item("StartActualDt")) <> CommonFxn.DateCheck.DateToString(dtObj) Then iVal = 1
                            dr(0).Item("StartActualDt") = dtObj
                        End If
                        dr(0).Item("IsActualDtDirty") = iVal

                        'Responsibility
                        dr(0).Item("SubTeamID") = Trim(arrVal(10))
                        dr(0).Item("JointResponsibilityID") = Val(arrVal(11))

                        'Qty
                        dr(0).Item("ReqdQty") = Val(arrVal(18))
                        dr(0).Item("ProdCapacity") = Val(arrVal(19))
                        dr(0).Item("MachineQty") = Val(arrVal(36))

                        'Remarks & Holiday
                        dr(0)("IsHoliday") = Trim(arrVal(20))
                        dr(0)("StartIsHoliday") = Trim(arrVal(21))
                        dr(0)("PlanIsHoliday") = Trim(arrVal(23))
                        dr(0)("SubTeamMemberID") = Trim(arrVal(24))

                        'Revision
                        dr(0).Item("EstimatedDtRevisionReason") = Val(arrVal(25))
                        dr(0).Item("EstimatedDtRevisionRemarks") = Trim(arrVal(26))

                        'Sub Activity
                        dr(0).Item("SubActEstimatedDt") = CommonFxn.DateCheck.GetStringToDate(arrVal(28))
                        dr(0).Item("SubActActualDt") = CommonFxn.DateCheck.GetStringToDate(arrVal(29))
                        dr(0).Item("SubActivityNextAction") = Trim(arrVal(30))
                        dr(0).Item("SubActivityNextActionRemarks") = Trim(arrVal(31))
                        dr(0).Item("SubActivityNextActionDs") = Trim(arrVal(32))
                        dr(0).Item("SubActivityDeleteLastAction") = Val(arrVal(33))

                        dr(0).Item("Resubmit") = Val(arrVal(34))
                        dr(0).Item("Applicable") = Val(arrVal(37))
                        dr(0).Item("AddOntext") = Trim(arrVal(38))

                        dr(0).Item("recDirty") = 1
                        blnDtlDirty = True
                    End If
                End If
            Next
            Return blnDtlDirty
        End Function
        Private Function GetOneValuesToOneField(ByVal dr As DataRow, ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, 0)
                If Not IsDBNull(dr.Item(strFieldName)) And strObjVal = "Null" Then
                    dr.Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dr.Item(strFieldName)) And strObjVal <> "Null" Then
                    dr.Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dr.Item(strFieldName)) And strObjVal <> "Null" Then
                    If dr.Item(strFieldName) <> strObjVal Then
                        dr.Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If dr.Item(strFieldName) <> strObjectValue Then
                    dr.Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
#End Region

#Region " Rework "
        Protected Sub btnRework_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick
            Dim strQry As String

            '    ' --- Check for Actual Date & Comment Log --------------------------
            '    strQry = "Select td.pRowID From TnADtl td " & _
            '        " Where td.TnAType = '" & strTnAType & "' " & _
            '        "       And td.ContextID = '" & arrContext(0) & "' " & _
            '        "       And td.ContextID2 " & IIf(Trim(arrContext(1)) = "", " is null ", " = '" & arrContext(1) & "' ") & " " & _
            '        "       And (td.ActualDt is not null " & _
            '        "           Or td.pRowID in (Select Comment.ContextID From Comment " & _
            '        "                   Where Comment.ContextID = td.pRowID " & _
            '        "                   And Comment.ContextType = td.TnAType) ) "
            '    Dataset = CommonFxn.GetData(strQry)
            '    If Dataset.Tables(0).Rows.Count > 0 Then
            '        ErrorCode2Msg("The work has started.  Cannot Regenerate")
            '        Exit Sub
            '    End If
            '    ' ------------------------------------------------------------------

            '    ' --- Check for Actual Date & Comment Log --------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to the Database")
                Exit Sub
            End If

            ' ----- Added by Mohit on 28 Aug 2015 ------------------------------
            strQry = "Delete TnAPendingTempRemarks Where TnAPendingTempID in (Select pRowID from TnAAlertTempDtl where TnAID " & _
              " in (Select pRowID From POTnA Where POTnA.POItemDtlRowID  = '" & Trim(strPOItemRowID) & "'))"
            If CommonFxn.ExecuteQuery(strQry, strContextID, "Resetting TnA", "TnADtl") < 0 Then
                ErrorCode2Msg("Could not re-generate Time & Activity Calendar")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            strQry = "Delete TnAAlertTempDtl Where TnaID in ( Select pRowID From POTnA Where POTnA.POItemDtlRowID = '" & Trim(strPOItemRowID) & "')"
            If CommonFxn.ExecuteQuery(strQry, strContextID, "Resetting TnA", "TnADtl") < 0 Then
                ErrorCode2Msg("Could not re-generate Time & Activity Calendar")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' ------------------------------------------------------------------

            strQry = " Delete POTnA Where POItemDtlRowID = '" & strPOItemRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strContextID, "Resetting TnA", "TnADtl") < 0 Then
                ErrorCode2Msg("Could not re-generate Time & Activity Calendar")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            strQry = " Update POItemDtl set StartDt=null, EndDt=null, ProdQty=0 where pRowID = '" & strPOItemRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strContextID, "Resetting TnA", "TnADtl") < 0 Then
                ErrorCode2Msg("Could not re-generate Time & Activity Calendar")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            strQry = " Update POItemDtlSizeDtl set ProdQty=0 where POItemDtlID = '" & strPOItemRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strContextID, "Resetting TnA", "TnADtl") < 0 Then
                ErrorCode2Msg("Could not re-generate Time & Activity Calendar")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")

            ' --- Redirect to TnA Generation Page ------------------------------
            strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                & "/TnA/TnATranx.aspx?OptionID=" & strOptionID _
                & "&TnAType=41 " _
                & "&ContextID=" & strContextID _
                & "&POItemRowID=" & strPOItemRowID _
                & "&ParentID=" & intParentID
            Response.Redirect(strQry)
            '    ' ------------------------------------------------------------------
        End Sub
#End Region

#Region " Revise "
        Protected Sub btnRevise_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRevise.ServerClick
            Dim intTnALoop, intShipDaysEarlier, intShipDaysNow, intActivityDaysEarlier, intActivityDaysNow As Integer
            Dim strQry As String
            Dim dtEstimatedDt, dtStartEstimatedDt, dtRevisedTnAEndDt As Date

            dtRevisedTnAEndDt = CommonFxn.DateCheck.GetStringToDate(Trim(Request("txtRevisedTnAEndDt")))

            intShipDaysEarlier = DateDiff(DateInterval.Day, dtContextInfo.Rows(0).Item("StartDt"), dtContextInfo.Rows(0).Item("EndDt"))
            intShipDaysNow = DateDiff(DateInterval.Day, dtContextInfo.Rows(0).Item("StartDt"), dtRevisedTnAEndDt)

            ' -- Load Activity List ------------------------------------------------------
            strQry = "Select PoTnA.pRowID, gdActivity.numVal3 As ActivityType, " & _
                " PoTnA.EstimatedDt, PoTnA.StartEstimatedDt, PoTnA.StartActualDt " & _
                " From PoTnA " & _
                " Inner JOin GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = POTnA.ActivityID " & _
                " Where PoTnA.PoItemDtlRowID = '" & Trim(strPOItemRowID) & "' And PoTnA.ActualDt is null " & _
                " Order by PoTnA.EstimatedDt, PoTnA.StartEstimatedDt, PoTnA.pRowID "
            Dataset = CommonFxn.GetData(strQry)
            ' ----------------------------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to the Database")
                Exit Sub
            End If

            For intTnALoop = 0 To Dataset.Tables(0).Rows.Count - 1
                dtStartEstimatedDt = Dataset.Tables(0).Rows(intTnALoop).Item("StartEstimatedDt")
                dtEstimatedDt = Dataset.Tables(0).Rows(intTnALoop).Item("EstimatedDt")

                ' Revise Estimated End Date
                intActivityDaysEarlier = DateDiff(DateInterval.Day, dtContextInfo.Rows(0).Item("StartDt"), dtEstimatedDt)
                intActivityDaysNow = intActivityDaysEarlier * intShipDaysNow / intShipDaysEarlier
                dtEstimatedDt = dtEstimatedDt.AddDays(intActivityDaysNow - intActivityDaysEarlier)
                If Not blnCanPlanOnHoliday Then dtEstimatedDt = FrontObject.GetWorkingDay(dtEstimatedDt, -1)

                ' Revise Estimated Start Date
                If IsDBNull(Dataset.Tables(0).Rows(intTnALoop).Item("StartActualDt")) Then
                    If InStr("__2__3__", "_" & Format(Dataset.Tables(0).Rows(intTnALoop).Item("ActivityType"), "0") & "_") > 0 Then
                        intActivityDaysEarlier = DateDiff(DateInterval.Day, dtContextInfo.Rows(0).Item("StartDt"), dtStartEstimatedDt)
                        intActivityDaysNow = intActivityDaysEarlier * intShipDaysNow / intShipDaysEarlier
                        dtStartEstimatedDt = dtStartEstimatedDt.AddDays(intActivityDaysNow - intActivityDaysEarlier)
                        If Not blnCanPlanOnHoliday Then dtStartEstimatedDt = FrontObject.GetWorkingDay(dtStartEstimatedDt, -1)
                    Else
                        dtStartEstimatedDt = dtEstimatedDt
                    End If
                End If

                strQry = " Update PoTnA set " & _
                    " StartEstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtStartEstimatedDt)) & ", " & _
                    " EstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEstimatedDt)) & ", " & _
                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & Dataset.Tables(0).Rows(intTnALoop).Item("pRowID") & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Revise Time & Activity Calendar!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            Next

            ' -- Update POItemDtl --------------------------------------------------------
            POFxn.UpdatePOItemProductionQty(strPOItemRowID)
            ' ----------------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            LoadData()

        End Sub
#End Region

#Region " Update Not Applicable Activity Data "
        Private Sub btnNotApplicable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnNotApplicable.ServerClick
            Dim strTemp, arrTemp(), arrVal(), strQry As String

            strTemp = Trim(Request("hdTnACalendar_NotApplicable"))
            If Trim(strTemp) = "" Then Return
            arrTemp = Split(strTemp, "|~!")
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to the Database")
                Exit Sub
            End If
            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "|")
                strQry = "Update POTnA Set recEnable = 0, Remarks = '" & Replace(arrVal(arrVal.Length - 1), "'", "''") & "' " & _
                    " From POTnA " & _
                    " Where POTnA.pRowID= '" & arrVal(0) & "' " & _
                    "   And Not Exists (Select 'true' From POItemDtl " & _
                    "                   Inner Join QRPOItemDtl On QRPOItemDtl.POItemDtlRowID = POItemDtl.pRowID " & _
                    "                   Inner Join QRFeedBackHdr Hdr On Hdr.pRowID = QRPOItemDtl.QRHdrID And Hdr.ActivityID = POTnA.ActivityID " & _
                    "                   Where POItemDtl.pRowID = POTnA.POItemDtlRowID) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Update Time & Activity Calendar!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            Next
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            LoadData()
        End Sub
#End Region

#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.TnACalendar,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('POTNAENTRY', TnACalendar, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------


            '' ---- System Alert Configuration -------------------------------------
            sbScript.Append(BuildClientSideScript_TnACalendar())
            '' ---------------------------------------------------------------------- 

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' ----------------------------------------------------------------------

            '' ----  Revise TnA -----------------------------------------------------
            sbScript.Append(" function ValidateRevisedTnAEndDt(){ " & vbNewLine)
            sbScript.Append("   var objRevTnAEndDt = GetObjectByID('txtRevisedTnAEndDt'); " & vbNewLine)
            sbScript.Append("   if(objRevTnAEndDt == null) return false; " & vbNewLine)
            sbScript.Append("   ValidatingDateField(objRevTnAEndDt, 0, 'hdRevisedTnAEndDt', 0, 0); " & vbNewLine)
            sbScript.Append("  if(compareDateV5('" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("EndDt")) & "', objRevTnAEndDt.value, 0) >= 0) {" & vbNewLine)
            sbScript.Append("       alert('Revised T n A Date should be later than the earlier T n A Date, which is " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("EndDt")) & "');" & vbNewLine)
            sbScript.Append("       objRevTnAEndDt.focus()" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   } " & vbNewLine)

            If intCanTargetBeyondEndDate < 2 And Not IsDBNull(dtContextInfo.Rows(0).Item("ExtendedDt")) Then
                sbScript.Append("   if(compareDateV5(objRevTnAEndDt.value, '" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ExtendedDt")) & "', 0) > 0) {" & vbNewLine)
                sbScript.Append("       alert('Revised T n A Date cannot exceed the Extended Delivery Date, which is " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ExtendedDt")) & "');" & vbNewLine)
                sbScript.Append("       objRevTnAEndDt.focus()" & vbNewLine)
                sbScript.Append("       return false;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            ElseIf intCanTargetBeyondEndDate < 2 And Not IsDBNull(dtContextInfo.Rows(0).Item("ConfirmDelDt")) Then
                sbScript.Append("   if(compareDateV5(objRevTnAEndDt.value, '" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ConfirmDelDt")) & "', 0) > 0) {" & vbNewLine)
                sbScript.Append("       alert('Revised T n A Date cannot exceed the Confirm Delivery Date, which is " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ConfirmDelDt")) & "');" & vbNewLine)
                sbScript.Append("       objRevTnAEndDt.focus()" & vbNewLine)
                sbScript.Append("       return false;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            ElseIf intCanTargetBeyondEndDate < 3 And Not IsDBNull(dtContextInfo.Rows(0).Item("ETDDate")) Then
                sbScript.Append("   if(compareDateV5(objRevTnAEndDt.value, '" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ETDDate")) & "', 0) > 0) {" & vbNewLine)
                sbScript.Append("       alert('Revised T n A Date cannot exceed the " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~25")) & " Confirm Delivery Date, which is " & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ETDDate")) & "');" & vbNewLine)
                sbScript.Append("       objRevTnAEndDt.focus()" & vbNewLine)
                sbScript.Append("       return false;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            End If
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)

            sbScript.Append(" function ReviseTnA() { " & vbNewLine)
            sbScript.Append("  if(GetAttributeByID('trReviseNow', '' ,'display') == ''){ " & vbNewLine)
            sbScript.Append("       SetAttributeByID('trReviseNow', '' ,'display', 'none');" & vbNewLine)
            sbScript.Append("       SetValueByID('btnReviseFeed', '', 'Revise T n A');" & vbNewLine)
            sbScript.Append("     }" & vbNewLine)
            sbScript.Append(" else" & vbNewLine)
            sbScript.Append("    {" & vbNewLine)
            sbScript.Append("        SetAttributeByID('trReviseNow', '' ,'display', '');" & vbNewLine)
            sbScript.Append("        SetValueByID('btnReviseFeed', '', 'Cancel');" & vbNewLine)
            sbScript.Append("        SetAttributeByID('txtRevisedTnAEndDt', '' ,'focus', '');" & vbNewLine)
            sbScript.Append("    }" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ----  Validate & Save Calendar ---------------------------------------
            sbScript.Append(" function ValidateTnA(){" & vbNewLine)
            sbScript.Append("   if(!TnACalendar_SaveTnA()) return false;" & vbNewLine)
            sbScript.Append("   SetAttributeByID('btnUpdate', '', 'click', '');" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Show All Activities ---------------------------------------
            sbScript.Append(" function ShowAllAct(){" & vbNewLine)
            sbScript.Append("   var url = window.location.href;" & vbNewLine)
            sbScript.Append("   url = url.substring(0,url.indexOf('&ActivityID='));" & vbNewLine)
            sbScript.Append("   window.location.href = url;" & vbNewLine)
            sbScript.Append("   return false;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            'If Not Page.IsPostBack Then
            '    sbScript.Append("   jsSetWindowPosition(760, screen.availHeight - 120, true);" & vbNewLine)
            'End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
