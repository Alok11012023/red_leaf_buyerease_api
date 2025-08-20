
Imports C1.Web.UI.Controls.C1Menu
Imports System.Reflection
Namespace BuyerEaseBH

    Partial Class ArticleEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dr_AllocatedMat(), dr_PendingMRP() As DataRow
        Public dtFormConfig, dtItemDtl, dtItemMaterial, dtMaterialType, dtItemMRPMaterial, dt_POItemMRPList, dt_POMRPData As DataTable
        Public strDescr, strRemoveStatus, strOptionID, strHdr_pRowID, sQuery, strAuditLog, sMaterialTypeString As String
        Public blnRefresh, blnShowCommercialInfo, blnAdd, blnEdit, blnView, blnClose, blnReady, blnRework, blnDelete, blnCancel, blnHold, blnApprove, blnRelease, blnDeallocate As Boolean
        Public intCloseMe, intMode, intDtFormat, iAllocateMat As Integer
        Public intExShowNoShow As FrontCommon.FormContentShow
        Public sFinYearID, sStoreName, sStoreID, sAllocationCancelID, sAllocationCancelMsg, sAllocation_Status, sAllocation_No, sAllocation_Date, sPO_RowID, sPO_Number, sPO_TempNo, sPO_BuyerNo, sPO_RDate, sPO_BuyerDate, sPO_Company, sPO_CompanyID, sPO_Customer, sPO_Vendor, sPO_Division, sPO_LR, sPO_MR, sPO_Buyer As String

        Public dtHdr, dtDtl As DataTable
        Public strMainID, strpRowID As String
        Public sCompanyID, sAssociateTypeID, sAssociateID, sAssociateDS, sAssoContactID, sArticalNo, sPurpose, sTranxDate, sStatus, sCancelReason, sCancelID, srecAddDT, sArticleIssueID, sArticleIssueDS, sNameOfRep As String
        Public iReturnable, iReadonlyMode As Integer
        Public iPageType As Integer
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

#Region "Page Load"
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(ArticleEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            'Query String Param
            strOptionID = Trim(Request("OptionID"))
            intMode = Val(Request("intMode"))
            strpRowID = Trim(Request("pRowID"))
            strMainID = Trim(Request("MainID"))
            iPageType = IIf(strOptionID = "301039000", 0, 1)
            strpRowID = IIf(intMode < 1, "", strpRowID)
            'Query String Param

            If intMode > 0 And strpRowID = "" Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not CommonFxn.CheckUserState(Request.RawUrl, Trim(strOptionID)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            If Not IsPostBack Then If Not LoadCommonObject() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            If Not LoadData() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            strDescr = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~01")
            btnUpdate.Attributes.Add("onclick", "return SaveValidation(0); ")
            btnReady.Attributes.Add("onclick", "return SaveValidation(1); ")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the " & strDescr & " ! ') ")
            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the work for " & strDescr & " ! ') ")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the " & strDescr & " ! ') ")
            'btnRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to REWORK the " & strVPOTypeDescr & " ! ') ")
            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CANCEL the " & strDescr & " ! ') ")
            'Add New VPO And VPO Validation

            ErrorCode2Msg()

            Me.Title = strDescr
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("ARTICLEENTRY")
            CheckMode()

            ' ----- Build Client Side Script -----------------------------------
            BuildClientSideScript()
            ' ------------------------------------------------------------------



            BuildDocMenu()
        End Sub
#End Region

#Region "Load Data"
        Private Function LoadCommonObject() As Boolean
            If Not IsPostBack Then
                FrontObject.FillCompany(cboCompany)
            End If
            Return True
        End Function
        Protected Function LoadData() As Boolean
            If iPageType < 1 Then Return LoadData_39() Else Return LoadData_40()
        End Function
        Protected Function LoadData_39() As Boolean
            sQuery = "Select AIH.pRowID,AIH.LocID,Isnull(AIH.IIVArticleNo,'') As IIVArticleNo,Isnull(AIH.ArticleSrNo,0) As ArticleSrNo,Isnull(AIH.CompanyID,'') As CompanyID,AIH.AssoType,AIH.AssoHdrID,Isnull(AIH.AssoContactID,'') As AssoContactID,Isnull(AIH.NameOfRep,'') As NameOfRep,AIH.ArticleDate," & _
                     "AIH.Purpose,AIH.IsReturnable,AIH.Status,Isnull(AIH.CancelID,'') As CancelID,Isnull(AIH.CancelReason,'') As CancelReason,Isnull(AIH.Remarks,'') As Remarks," & _
                     "AIH.recDirty,AIH.recEnable,AIH.recUser,AIH.recdt,AIH.recAddUser,AIH.recAdddt,Isnull(Asso.DisplayName,'') As AssoHdrDS," & _
                     "ISNULL(Addum.UserName,'') As recAddUserName, ISNULL(um.UserName,'') As recUserName,'' As ArticleIssueHdrID,'' As ArticleIssueHdrDS,(Case When RTrim(LTrim(Isnull(ARH.pRowID,'')))='' Then 0 Else 1 End) As RecordExist " & _
                     "from ArticleIssueHdr AIH " & _
                     "Left Join UserMaster um On um.pUserID = AIH.recUser " & _
                     "Left Join UserMaster Addum On Addum.pUserID = AIH.recAddUser " & _
                     "Left JOIN AssoHeader Asso On Asso.pRowID = AIH.AssoHdrID " & _
                     "Left Join ArticleReceiveHdr ARH on  ARH.ArticleIssueHdrID=AIH.pRowID " & _
                     "Where AIH.pRowID='" & strpRowID & "' "
            sQuery &= "          " & Chr(253) & "            "

            sQuery &= "Select AID.pRowID,AID.ArticleIssueHdrID,AID.SampleRqstHdrID,Isnull(AID.SizeID,'') As SizeID,Isnull(AID.ColorID,'') As ColorID,AID.ItemID,Isnull(AID.Qty,0) As Qty,AID.recEnable,AID.recDirty,"
            sQuery &= "Left(ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))) as Item_Code, "
            sQuery &= "Itm.IntroCode As Item_Ref_No, LTRIM(RTRIM(Itm.ItemDescr)) As Item_Description, "
            sQuery &= "isnull(GenMst.NumVal1,0) As NumVal1, isnull(GenMst.NumVal2,0) As NumVal2,isnull(GenMst.NumVal3,0) As NumVal3, "
            sQuery &= "Isnull(SRH.pRowiD,'') As SampleRqstHdrDS,Isnull(Color.MainDescr,'') As ColorDS "
            sQuery &= "from ArticleIssueDtl AID "
            sQuery &= "Inner Join ItemMst Itm on Itm.pRowID=AID.ItemID "
            sQuery &= "Left Join GenMst on GenMst.pGenRowID = Itm.ProdID And GenID = '035'  "
            sQuery &= "Left Join SampleRqstHdr SRH on SRH.pRowID=AID.SampleRqstHdrID "
            sQuery &= "Left Join GenMst Color On Color.pGenRowID=AID.ColorID And Color.GenID='010' "
            sQuery &= "Where AID.ArticleIssueHdrID='" & strpRowID & "' "

            DataSet = CommonFxn.GetData(sQuery)
            dtHdr = DataSet.Tables(0)
            dtDtl = DataSet.Tables(1)
            If intMode < 1 Then
                AddHeaderMode()
            End If


            If dtHdr.Rows.Count < 1 Then Return False


            sAssociateTypeID = Trim(dtHdr.Rows(0).Item("AssoType"))
            sAssociateID = Trim(dtHdr.Rows(0).Item("AssoHdrID"))
            sAssociateDS = Trim(dtHdr.Rows(0).Item("AssoHdrDS"))
            sAssoContactID = Trim(dtHdr.Rows(0).Item("AssoContactID"))

            sCompanyID = Trim(dtHdr.Rows(0).Item("CompanyID"))
            sArticalNo = Trim(dtHdr.Rows(0).Item("IIVArticleNo"))

            sPurpose = Trim(dtHdr.Rows(0).Item("Purpose"))

            sTranxDate = Trim(dtHdr.Rows(0).Item("ArticleDate"))
            sNameOfRep = Trim(dtHdr.Rows(0).Item("NameOfRep"))

            iReturnable = Val(dtHdr.Rows(0).Item("IsReturnable"))
            sStatus = Trim(dtHdr.Rows(0).Item("Status"))

            sCancelID = Trim(dtHdr.Rows(0).Item("CancelID"))
            sCancelReason = Trim(dtHdr.Rows(0).Item("CancelReason"))
            srecAddDT = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("recAddDT"))

            If (Val(sAssociateTypeID) < 2) Then
                ' FrontObject.FillAssociateContact(cboAssocontact, "01", sAssociateID, "[Not Selected]")
            Else
                'FrontObject.FillAssociateContact(cboAssocontact, "02", sAssociateID, "[Not Selected]")
            End If

            'If cboAssocontact.Items.Count > 0 Then FrontObject.FindDropDown(cboAssocontact, sAssoContactID)

            If Not IsPostBack Then
                FrontObject.FindDropDown(cboCompany, sCompanyID)
                FrontObject.FindDropDown(cboAssociateType, sAssociateTypeID)
                FrontObject.FindDropDown(cboPurpose, sPurpose)

            End If

            Return True
        End Function

        Protected Function LoadData_40() As Boolean
            sQuery = "Select AIH.pRowID,AIH.LocID,Isnull(AIH.IIVArticleNo,'') As IIVArticleNo,Isnull(AIH.ArticleSrNo,0) As ArticleSrNo,Isnull(AIH.CompanyID,'') As CompanyID,AIH.AssoType,AIH.AssoHdrID,Isnull(AIH.AssoContactID,'') As AssoContactID,Isnull(AIH.NameOfRep,'') As NameOfRep,AIH.ArticleDate," & _
                     "AIH.Purpose,AIH.Status,Isnull(AIH.CancelID,'') As CancelID,Isnull(AIH.CancelReason,'') As CancelReason,Isnull(AIH.Remarks,'') As Remarks," & _
                     "AIH.recDirty,AIH.recEnable,AIH.recUser,AIH.recdt,AIH.recAddUser,AIH.recAdddt,Isnull(Asso.DisplayName,'') As AssoHdrDS," & _
                     "ISNULL(Addum.UserName,'') As recAddUserName, ISNULL(um.UserName,'') As recUserName,AIH.ArticleIssueHdrID,Isnull(AISSUE.IIVArticleNo,'') As ArticleIssueHdrDS,0 As IsReturnable,0 As RecordExist " & _
                     "from ArticleReceiveHdr AIH " & _
                     "Inner Join ArticleIssueHdr AISSUE On AISSUE.pRowID = AIH.ArticleIssueHdrID " & _
                     "Left Join UserMaster um On um.pUserID = AIH.recUser " & _
                     "Left Join UserMaster Addum On Addum.pUserID = AIH.recAddUser " & _
                     "Left JOIN AssoHeader Asso On Asso.pRowID = AIH.AssoHdrID " & _
                     "Where AIH.pRowID='" & strpRowID & "' "
            sQuery &= "          " & Chr(253) & "            "

            sQuery &= "Select AID.pRowID,AID.ArticleReceiveHdrID As ArticleIssueHdrID,AID.SampleRqstHdrID,Isnull(AID.SizeID,'') As SizeID,Isnull(AID.ColorID,'') As ColorID,AID.ItemID,Isnull(AID.Qty,0) As Qty,AID.recEnable,AID.recDirty,"
            sQuery &= "Left(ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))) as Item_Code, "
            sQuery &= "Itm.IntroCode As Item_Ref_No, LTRIM(RTRIM(Itm.ItemDescr)) As Item_Description, "
            sQuery &= "isnull(GenMst.NumVal1,0) As NumVal1, isnull(GenMst.NumVal2,0) As NumVal2,isnull(GenMst.NumVal3,0) As NumVal3, "
            sQuery &= "Isnull(SRH.pRowiD,'') As SampleRqstHdrDS,Isnull(Color.MainDescr,'') As ColorDS "
            sQuery &= "from ArticleReceiveDtl AID "
            sQuery &= "Inner Join ItemMst Itm on Itm.pRowID=AID.ItemID "
            sQuery &= "Left Join GenMst on GenMst.pGenRowID = Itm.ProdID And GenID = '035'  "
            sQuery &= "Left Join SampleRqstHdr SRH on SRH.pRowID=AID.SampleRqstHdrID "
            sQuery &= "Left Join GenMst Color On Color.pGenRowID=AID.ColorID And Color.GenID='010' "
            sQuery &= "Where AID.ArticleReceiveHdrID='" & strpRowID & "' "

            DataSet = CommonFxn.GetData(sQuery)
            dtHdr = DataSet.Tables(0)
            dtDtl = DataSet.Tables(1)
            If intMode < 1 Then
                AddHeaderMode()
            End If


            If dtHdr.Rows.Count < 1 Then Return False
            

            sAssociateTypeID = Trim(dtHdr.Rows(0).Item("AssoType"))
            sAssociateID = Trim(dtHdr.Rows(0).Item("AssoHdrID"))
            sAssociateDS = Trim(dtHdr.Rows(0).Item("AssoHdrDS"))
            sAssoContactID = Trim(dtHdr.Rows(0).Item("AssoContactID"))

            sCompanyID = Trim(dtHdr.Rows(0).Item("CompanyID"))
            sArticalNo = Trim(dtHdr.Rows(0).Item("IIVArticleNo"))
            sNameOfRep = Trim(dtHdr.Rows(0).Item("NameOfRep"))
            sPurpose = Trim(dtHdr.Rows(0).Item("Purpose"))

            sTranxDate = Trim(dtHdr.Rows(0).Item("ArticleDate"))

            iReturnable = Val(dtHdr.Rows(0).Item("IsReturnable"))
            sStatus = Trim(dtHdr.Rows(0).Item("Status"))

            sCancelID = Trim(dtHdr.Rows(0).Item("CancelID"))
            sCancelReason = Trim(dtHdr.Rows(0).Item("CancelReason"))
            srecAddDT = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("recAddDT"))
            sArticleIssueDS = Trim(dtHdr.Rows(0).Item("ArticleIssueHdrDS"))
            sArticleIssueID = Trim(dtHdr.Rows(0).Item("ArticleIssueHdrID"))

            If (Val(sAssociateTypeID) < 2) Then
                'FrontObject.FillAssociateContact(cboAssocontact, "01", sAssociateID, "[Not Selected]")
            Else
                'FrontObject.FillAssociateContact(cboAssocontact, "02", sAssociateID, "[Not Selected]")
            End If

            'If cboAssocontact.Items.Count > 0 Then FrontObject.FindDropDown(cboAssocontact, sAssoContactID)

            If Not IsPostBack Then
                FrontObject.FindDropDown(cboCompany, sCompanyID)
                FrontObject.FindDropDown(cboAssociateType, sAssociateTypeID)
                FrontObject.FindDropDown(cboPurpose, sPurpose)
            End If

            Return True
        End Function
        
        Public Sub AddHeaderMode()
            Dim dRow As DataRow
            dRow = dtHdr.NewRow()
            dRow.Item("pRowID") = ""
            dRow.Item("LocID") = ""
            dRow.Item("IIVArticleNo") = ""
            dRow.Item("ArticleSrNo") = 0
            dRow.Item("CompanyID") = ""
            dRow.Item("AssoType") = ""
            dRow.Item("AssoHdrID") = ""
            dRow.Item("AssoHdrDS") = ""
            dRow.Item("AssoContactID") = ""
            dRow.Item("ArticleDate") = Format(Now, "dd/MMM/yyyy")
            dRow.Item("Purpose") = ""
            dRow.Item("RecordExist") = 0
            dRow.Item("CancelID") = ""
            dRow.Item("CancelReason") = ""
            dRow.Item("Remarks") = ""
            dRow.Item("Status") = "00"
            dRow.Item("recEnable") = 0
            dRow.Item("recDirty") = 0
            dRow.Item("recUser") = CommonFxn.User.Name
            dRow.Item("recAddDt") = Format(Now, "dd/MMM/yyyy")
            dRow.Item("recDt") = Format(Now, "dd/MMM/yyyy")
            dRow.Item("recAddUser") = CommonFxn.User.Name
            dRow.Item("NameOfRep") = ""
            'Issued in Issue Only
            dRow.Item("IsReturnable") = 0

            'Issued in Recieve Only
            dRow.Item("ArticleIssueHdrID") = ""
            dRow.Item("ArticleIssueHdrDS") = ""

            dtHdr.Rows.Add(dRow)
        End Sub

#End Region

#Region "Validation"
        Protected Sub CheckMode()
            Dim iStatus, IsRelAndDe As Integer
            Dim dr() As DataRow
            IsRelAndDe = Val(dtHdr.Rows(0).Item("RecordExist"))
            iStatus = Val(sStatus)
            
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") 'Add
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") 'Edit
            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") 'View

            blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018") 'Hold

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") 'Approve
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") 'Delete
            blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024") 'Close

            blnCancel = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024") 'Cancel

            If iStatus > 0 Then iReadonlyMode = 1 Else iReadonlyMode = 0
            If intMode > 0 And iPageType > 0 Then
                iReadonlyMode = IIf(iStatus = 0, 2, 1)
            End If
            If iStatus = 0 Then blnReady = blnEdit : blnRework = False : blnApprove = False : blnClose = False
            If iStatus = 18 Then blnRework = blnHold : blnHold = False : blnApprove = False : blnClose = False : blnEdit = False

            If iStatus = 20 Then blnRework = blnEdit : blnEdit = False : blnReady = False : blnClose = False

            If iStatus = 50 Then blnRework = False : blnApprove = False : blnEdit = False : blnReady = False : blnClose = False : blnDelete = False : blnCancel = False : blnHold = False

            If iStatus = 70 Then blnRework = blnApprove : blnApprove = False : blnEdit = False : blnReady = False : blnHold = False : blnDelete = False
            If iStatus = 65 Then blnRework = False : blnApprove = False : blnEdit = False : blnReady = False : blnHold = False : blnDelete = False : blnCancel = False : blnClose = False

            If iReadonlyMode > 0 Then
                cboAssociateType.Enabled = False
                cboCompany.Enabled = False
                cboPurpose.Enabled = False
            End If

            btnUpdate.Visible = blnAdd : btnUpdate.Visible = blnEdit : btnReady.Visible = blnReady : btnRework.Visible = blnRework And IsRelAndDe < 1 : btnHold.Visible = blnHold And IsRelAndDe < 1
            btnApprove.Visible = blnApprove : btnCancel.Visible = blnCancel And IsRelAndDe < 1 : btnClose.Visible = blnClose : btnDelete.Visible = blnDelete And IsRelAndDe < 1
        End Sub
        Private Sub BuildDocMenu()
            Dim c1MenuItem As New C1MenuItem
            mnuPOOptions.Items.Clear()
            If btnUpdate.Visible And intMode = 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Save", "javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")", "..\..\sysImages\add.gif")
                mnuPOOptions.Items.Add(c1MenuItem)
            End If

            If intMode > 0 Then
                If btnUpdate.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")", "..\..\sysImages\add.gif")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If

                ' --- Ready VPO ------------------------------------btnReady
                If btnReady.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Ready", "javascript:ClickServerSizeButton(" & Chr(34) & btnReady.ClientID & Chr(34) & ")", "..\..\sysImages\ready_star.gif")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If

                ' --- Hold VPO ------------------------------------btnHold
                If btnHold.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Hold", "javascript:ClickServerSizeButton(" & Chr(34) & btnHold.ClientID & Chr(34) & ")", FrontObject.CommonStatus(20))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Rework PO -----------------------------------
                If btnRework.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.UndoIcon))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Approve PO Mat----------------------------------
                If btnApprove.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Approve & Lock", "javascript:ClickServerSizeButton(" & Chr(34) & btnApprove.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(70, , True))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

             
                ' --- Cancel PO -----------------------------------btnCancel
                If btnCancel.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Cancel", "javascript:CancelAllocation(" & Chr(34) & btnCancelSet.ClientID & Chr(34) & ")", FrontObject.CommonStatus(50))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------


                ' --- Close PO -----------------------------------
                If btnClose.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")", FrontObject.CommonStatus(65))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Delete PO -----------------------------------
                If btnDelete.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.CrossRed))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Print Article -----------------------------------
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Print", "javascript:jsCallMasterForm(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & "," & Chr(34) & "4" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & strpRowID & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",'ARTICLE" & strMainID & "',1)", "..\..\sysImages\Print.jpg")
                mnuPOOptions.Items.Add(c1MenuItem)
                mnuPOOptions.Items(mnuPOOptions.Items.Count - 1).DisplayVisible = Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1

            End If

        End Sub
#End Region

#Region "Button Event"
        Private Sub SaveBtn_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim blnHdr, blnDtl As Boolean
            blnHdr = GetHeaderValue()
            If intMode > 0 And iPageType < 1 Then blnDtl = GetDetailValue()

            'DataBase Connect-----------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            If iPageType < 1 Then
                If Not InsUpdHeader_39(blnHdr, blnDtl) Then Exit Sub
            Else
                If Not InsUpdHeader_40(blnHdr, blnDtl) Then Exit Sub
            End If



            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            blnRefresh = True
            If intMode < 1 Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "script", "ArticleHeaderCreate('" & strpRowID & "','" & strOptionID & "','" & strMainID & "',1," & IIf(blnRefresh, 1, 0) & ");", True)
            Else
                LoadData()
            End If

        End Sub

        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnCancelSet.ServerClick, btnHold.ServerClick, btnRework.ServerClick, btnApprove.ServerClick, btnReady.ServerClick, btnCancelSet.ServerClick
            Dim strAllocationStatus As String
            Select Case UCase(sender.id)
                Case "BTNCANCELSET"
                    strAllocationStatus = "50"
                Case "BTNCLOSE"
                    strAllocationStatus = "65"
                Case "BTNHOLD"
                    strAllocationStatus = "18"
                Case "BTNAPPROVE"
                    strAllocationStatus = "70"
                Case "BTNREADY"
                    strAllocationStatus = "20"
                Case "BTNREWORK"
                    strAllocationStatus = "00"
                Case Else
                    strAllocationStatus = "00"
            End Select

            If Not UpdateStatus(strHdr_pRowID, strAllocationStatus, Trim(Request("hdCancelReason"))) Then
                Exit Sub
            End If



            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--BTNDELETE--", UCase(sender.id)) > 0, 1, 0)

            If intCloseMe = 0 Then LoadData()

            blnRefresh = True

        End Sub

        Private Sub Delete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            'DataBase Connect-----------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If


            If iPageType < 1 Then
                sQuery = "Delete From  ArticleIssueDtl  Where ArticleIssueHdrID='" & strpRowID & "'"
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Delete Article Details!!")
                    Exit Sub
                End If
                sQuery = "Delete From  ArticleIssueHdr  Where pRowID='" & strpRowID & "'"
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Delete Article Header!!")
                    Exit Sub
                End If

            Else
                sQuery = "Delete From  ArticleReceiveDtl  Where ArticleReceiveHdrID='" & strpRowID & "'"
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Delete Article Details!!")
                    Exit Sub
                End If
                sQuery = "Delete From  ArticleReceiveHdr  Where pRowID='" & strpRowID & "'"
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Delete Article Header!!")
                    Exit Sub
                End If

            End If


            CommonFxn.ExecuteQuery("Commit Tran")
            intCloseMe = 1 : blnRefresh = True
        End Sub
#End Region

#Region "Insert Update Data"
        Private Function InsUpdHeader_39(ByVal blnHdr As Boolean, ByVal blnDtl As Boolean) As Boolean
            If CommonFxn.CodeGenerationLogic.IsFeedable(strMainID) Then
                If Trim(dtHdr.Rows(0).Item("IIVArticleNo")) = "" Then
                    ErrorCode2Msg("Article number could not blank!!!")
                    Return False
                End If
                Dim Ds As DataSet
                sQuery = " Select pRowID,ArticleDate from ArticleIssueHdr Where Isnull(IIVArticleNo,'')<>'' And Isnull(IIVArticleNo,'') = '" & Trim(dtHdr.Rows(0).Item("IIVArticleNo")) & "' "
                If strpRowID <> "" Then
                    sQuery &= " And pRowID <> '" & Trim(strpRowID) & "' "
                End If
                Ds = CommonFxn.GetData(sQuery)

                If Ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("The " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strMainID & "~" & strMainID & "")) & " (" & Trim(Trim(dtHdr.Rows(0).Item("IIVArticleNo"))) & ") has already being entered " _
                        & "on " & CommonFxn.DateCheck.DateToString(Ds.Tables(0).Rows(0).Item("ArticleDate"), intDtFormat, True, True) & ". ")
                    Return False
                End If
            End If

            If blnHdr Then

                If intMode < 1 Then
                    strpRowID = CommonFxn.GenerateNewID("ArticleIssueHdr")
                    sQuery = "Insert Into ArticleIssueHdr([pRowID],[LocID],[IIVArticleNo],[ArticleSrNo],[CompanyID],[AssoType],[AssoHdrID],[AssoContactID], " & _
                        "[ArticleDate],[Purpose],NameOfRep,[IsReturnable],[Remarks],[Status],[recDirty],[recEnable],[recUser],[recdt],[recAddUser],[recAdddt])" & _
                        "Values('" & strpRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & Trim(dtHdr.Rows(0).Item("IIVArticleNo")) & "',0,'" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "', " & _
                        "'" & Trim(dtHdr.Rows(0).Item("AssoType")) & "','" & Trim(dtHdr.Rows(0).Item("AssoHdrID")) & "'," & _
                        "" & IIf(Trim(dtHdr.Rows(0).Item("AssoContactID")) <> "", "'" & Trim(dtHdr.Rows(0).Item("AssoContactID")) & "'", "NULL") & "," & _
                        "" & IIf(Trim(dtHdr.Rows(0).Item("ArticleDate")) <> "", CommonFxn.DateCheck.GetStr2DateToSave(Trim(dtHdr.Rows(0).Item("ArticleDate"))), " getdate() ") & "," & _
                        "'" & Trim(dtHdr.Rows(0).Item("Purpose")) & "','" & Trim(dtHdr.Rows(0).Item("NameOfRep")) & "'," & Val(dtHdr.Rows(0).Item("IsReturnable")) & ",'" & Trim(dtHdr.Rows(0).Item("Remarks")) & "'," & _
                        "'00',1,1,'" & CommonFxn.User.ID & "',GetDate(),'" & CommonFxn.User.ID & "',Getdate() )"
                Else

                    sQuery = " Update ArticleIssueHdr Set " & _
                       "IIVArticleNo='" & dtHdr.Rows(0).Item("IIVArticleNo") & "', " & _
                       "CompanyID='" & dtHdr.Rows(0).Item("CompanyID") & "', " & _
                       "AssoType='" & dtHdr.Rows(0).Item("AssoType") & "', " & _
                       "AssoHdrID='" & dtHdr.Rows(0).Item("AssoHdrID") & "', " & _
                       "AssoContactID=" & IIf(Trim(dtHdr.Rows(0).Item("AssoContactID")) <> "", "'" & Trim(dtHdr.Rows(0).Item("AssoContactID")) & "'", "NULL") & ", " & _
                       "Purpose='" & dtHdr.Rows(0).Item("Purpose") & "', " & _
                       "NameOfRep='" & dtHdr.Rows(0).Item("NameOfRep") & "', " & _
                       "ArticleDate=" & CommonFxn.DateCheck.GetStr2DateToSave(dtHdr.Rows(0).Item("ArticleDate")) & ", " & _
                       "IsReturnable=" & Val(dtHdr.Rows(0).Item("IsReturnable")) & ", " & _
                       "Remarks='" & dtHdr.Rows(0).Item("Remarks") & "', " & _
                       "recEnable=1, recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                       " Where pRowID = '" & strpRowID & "' "


                End If

                If CommonFxn.ExecuteQuery(sQuery, strpRowID, IIf(intMode > 0, "Updation", "Insertion"), "ArticleIssueHdr") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not " & IIf(intMode > 0, "update", "save") & " " & strDescr & " Header!!")
                    Return False
                End If

            End If
            '----------------------------------------------Generate Article Number-----------------------
            CommonFxn.CodeGenerationLogic.GenerateNumber(strMainID, strpRowID)
            '----------------------------------------------Generate Article Number-----------------------

            If intMode > 0 And blnDtl Then
                If Not InsUpdDetail_39() Then
                    ErrorCode2Msg("Could not update " & strDescr & " Detail!!")
                    Return False
                End If
            End If
            Return True
        End Function

        Private Function InsUpdHeader_40(ByVal blnHdr As Boolean, ByVal blnDtl As Boolean) As Boolean
            If CommonFxn.CodeGenerationLogic.IsFeedable(strMainID) Then
                If Trim(dtHdr.Rows(0).Item("IIVArticleNo")) = "" Then
                    ErrorCode2Msg("Article number could not blank!!!")
                    Return False
                End If

                If Trim(dtHdr.Rows(0).Item("ArticleIssueHdrID")) = "" Then
                    ErrorCode2Msg("Select Article Issue challan ref!!!")
                    Return False
                End If

                Dim Ds As DataSet
                sQuery = " Select pRowID,ArticleDate from ArticleReceiveHdr Where Isnull(IIVArticleNo,'')<>'' And Isnull(IIVArticleNo,'') = '" & Trim(dtHdr.Rows(0).Item("IIVArticleNo")) & "' "
                If strpRowID <> "" Then
                    sQuery &= " And pRowID <> '" & Trim(strpRowID) & "' "
                End If
                Ds = CommonFxn.GetData(sQuery)

                If Ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("The " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strMainID & "~" & strMainID & "")) & " (" & Trim(Trim(dtHdr.Rows(0).Item("IIVArticleNo"))) & ") has already being entered " _
                        & "on " & CommonFxn.DateCheck.DateToString(Ds.Tables(0).Rows(0).Item("ArticleDate"), intDtFormat, True, True) & ". ")
                    Return False
                End If
            End If

            If blnHdr Then

                If intMode < 1 Then
                    strpRowID = CommonFxn.GenerateNewID("ArticleReceiveHdr")
                    sQuery = "Insert Into ArticleReceiveHdr([pRowID],[LocID],[IIVArticleNo],[ArticleSrNo],[CompanyID],[AssoType],[AssoHdrID],[AssoContactID], " & _
                        "[ArticleDate],[Purpose],NameOfRep,[ArticleIssueHdrID],[Remarks],[Status],[recDirty],[recEnable],[recUser],[recdt],[recAddUser],[recAdddt])" & _
                        "Values('" & strpRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & Trim(dtHdr.Rows(0).Item("IIVArticleNo")) & "',0,'" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "', " & _
                        "'" & Trim(dtHdr.Rows(0).Item("AssoType")) & "','" & Trim(dtHdr.Rows(0).Item("AssoHdrID")) & "'," & _
                        "" & IIf(Trim(dtHdr.Rows(0).Item("AssoContactID")) <> "", "'" & Trim(dtHdr.Rows(0).Item("AssoContactID")) & "'", "NULL") & "," & _
                        "" & IIf(Trim(dtHdr.Rows(0).Item("ArticleDate")) <> "", CommonFxn.DateCheck.GetStr2DateToSave(Trim(dtHdr.Rows(0).Item("ArticleDate"))), " getdate() ") & "," & _
                        "'" & Trim(dtHdr.Rows(0).Item("Purpose")) & "','" & Trim(dtHdr.Rows(0).Item("NameOfRep")) & "','" & Trim(dtHdr.Rows(0).Item("ArticleIssueHdrID")) & "','" & Trim(dtHdr.Rows(0).Item("Remarks")) & "'," & _
                        "'00',1,1,'" & CommonFxn.User.ID & "',GetDate(),'" & CommonFxn.User.ID & "',Getdate() )"
                Else

                    sQuery = " Update ArticleReceiveHdr Set " & _
                       "IIVArticleNo='" & dtHdr.Rows(0).Item("IIVArticleNo") & "', " & _
                       "CompanyID='" & dtHdr.Rows(0).Item("CompanyID") & "', " & _
                       "AssoType='" & dtHdr.Rows(0).Item("AssoType") & "', " & _
                       "AssoHdrID='" & dtHdr.Rows(0).Item("AssoHdrID") & "', " & _
                       "AssoContactID=" & IIf(Trim(dtHdr.Rows(0).Item("AssoContactID")) <> "", "'" & Trim(dtHdr.Rows(0).Item("AssoContactID")) & "'", "NULL") & ", " & _
                       "Purpose='" & dtHdr.Rows(0).Item("Purpose") & "', " & _
                       "NameOfRep='" & dtHdr.Rows(0).Item("NameOfRep") & "', " & _
                       "ArticleDate=" & CommonFxn.DateCheck.GetStr2DateToSave(dtHdr.Rows(0).Item("ArticleDate")) & ", " & _
                       "ArticleIssueHdrID='" & dtHdr.Rows(0).Item("ArticleIssueHdrID") & "', " & _
                       "Remarks='" & dtHdr.Rows(0).Item("Remarks") & "', " & _
                       "recEnable=1, recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                       " Where pRowID = '" & strpRowID & "' "


                End If

                If CommonFxn.ExecuteQuery(sQuery, strpRowID, IIf(intMode > 0, "Updation", "Insertion"), "ArticleReceiveHdr") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not " & IIf(intMode > 0, "update", "save") & " " & strDescr & " Header!!")
                    Return False
                End If

            End If
            '----------------------------------------------Generate Article Number-----------------------
            CommonFxn.CodeGenerationLogic.GenerateNumber(strMainID, strpRowID)
            '----------------------------------------------Generate Article Number-----------------------

            If intMode < 1 Then
                If Not InsertDetail_40(strpRowID, dtHdr.Rows(0).Item("ArticleIssueHdrID")) Then
                    ErrorCode2Msg("Could not insert " & strDescr & " Detail!!")
                    Return False
                End If
            End If
            Return True
        End Function

        Private Function InsUpdDetail_39() As Boolean
            Dim IsSelected, iError As Integer
            Dim spRowID As String

            For M = 0 To dtDtl.Rows.Count - 1
                spRowID = Trim(dtDtl.Rows(M).Item("pRowID"))
                IsSelected = Val(dtDtl.Rows(M).Item("recEnable"))
                If spRowID = "N" And IsSelected > 0 Then
                    spRowID = CommonFxn.GenerateNewID("ArticleIssueDtl")
                    sQuery = "Insert Into ArticleIssueDtl(pRowID,LocID,ArticleIssueHdrID,ItemID,ColorID,SizeID,Qty,SampleRqstHdrID,recDirty,recEnable,recUser,recdt,recAddUser,recAdddt)"
                    sQuery &= " Values ("
                    sQuery &= "'" & spRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & strpRowID & "','" & Trim(dtDtl.Rows(M).Item("ItemID")) & "',"
                    sQuery &= "'" & Trim(dtDtl.Rows(M).Item("ColorID")) & "','" & Trim(dtDtl.Rows(M).Item("SizeID")) & "'," & Val(dtDtl.Rows(M).Item("Qty")) & ","
                    sQuery &= "'" & Trim(dtDtl.Rows(M).Item("SampleRqstHdrID")) & "',"
                    sQuery &= "1,1,'" & CommonFxn.User.ID & "',Getdate(),'" & CommonFxn.User.ID & "',Getdate())"
                    If CommonFxn.ExecuteQuery(sQuery, spRowID, "Insertion", "ArticleIssueDtl") < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Return False
                    End If
                Else
                    If IsSelected = 1 Then
                        sQuery = "Update ArticleIssueDtl Set "
                        sQuery &= "Qty=" & Val(dtDtl.Rows(M).Item("Qty")) & ","
                        sQuery &= "ColorID='" & Trim(dtDtl.Rows(M).Item("ColorID")) & "',"
                        sQuery &= "SampleRqstHdrID='" & Trim(dtDtl.Rows(M).Item("SampleRqstHdrID")) & "',"
                        sQuery &= "recUser='" & CommonFxn.User.ID & "',"
                        sQuery &= "recDt=Getdate() "
                        sQuery &= "Where pRowID='" & spRowID & "'"
                        iError = CommonFxn.ExecuteQuery(sQuery, spRowID, "Updation", "ArticleIssueDtl")
                        If iError < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            sQuery = "|" & CommonFxn.ErrObj.ErrorMessage & vbNewLine & sQuery & "|"
                            Return False
                        End If
                    Else
                        sQuery = "Delete From  ArticleIssueDtl  Where pRowID='" & spRowID & "'"
                        If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            Return False
                        End If
                    End If

                End If
            Next

            Return True
        End Function

        Private Function InsUpdDetail_40(ByVal sArticleIssueID As String) As Boolean
            Dim IsSelected, iError As Integer
            Dim spRowID As String

            For M = 0 To dtDtl.Rows.Count - 1
                spRowID = Trim(dtDtl.Rows(M).Item("pRowID"))
                IsSelected = Val(dtDtl.Rows(M).Item("recEnable"))
                If spRowID = "N" And IsSelected > 0 Then
                    spRowID = CommonFxn.GenerateNewID("ArticleReceiveDtl")
                    sQuery = "Insert Into ArticleReceiveDtl(pRowID,LocID,ArticleReceiveHdrID,ItemID,ColorID,SizeID,Qty,SampleRqstHdrID,recDirty,recEnable,recUser,recdt,recAddUser,recAdddt)"
                    sQuery &= " Values ("
                    sQuery &= "'" & spRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & strpRowID & "','" & Trim(dtDtl.Rows(M).Item("ItemID")) & "',"
                    sQuery &= "'" & Trim(dtDtl.Rows(M).Item("ColorID")) & "','" & Trim(dtDtl.Rows(M).Item("SizeID")) & "'," & Val(dtDtl.Rows(M).Item("Qty")) & ","
                    sQuery &= "'" & Trim(dtDtl.Rows(M).Item("SampleRqstHdrID")) & "',"
                    sQuery &= "1,1,'" & CommonFxn.User.ID & "',Getdate(),'" & CommonFxn.User.ID & "',Getdate())"
                    If CommonFxn.ExecuteQuery(sQuery, spRowID, "Insertion", "ArticleReceiveDtl") < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Return False
                    End If
                Else
                    If IsSelected = 1 Then
                        sQuery = "Update ArticleReceiveDtl Set "
                        sQuery &= "Qty=" & Val(dtDtl.Rows(M).Item("Qty")) & ","
                        sQuery &= "ColorID='" & Trim(dtDtl.Rows(M).Item("ColorID")) & "',"
                        sQuery &= "recUser='" & CommonFxn.User.ID & "',"
                        sQuery &= "recDt=Getdate() "
                        sQuery &= "Where pRowID='" & spRowID & "'"
                        iError = CommonFxn.ExecuteQuery(sQuery, spRowID, "Updation", "ArticleReceiveDtl")
                        If iError < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            sQuery = "|" & CommonFxn.ErrObj.ErrorMessage & vbNewLine & sQuery & "|"
                            Return False
                        End If
                    Else
                        sQuery = "Delete From  ArticleReceiveDtl  Where pRowID='" & spRowID & "'"
                        If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            Return False
                        End If
                    End If

                End If
            Next

            Return True
        End Function

        Private Function InsertDetail_40(ByRef AReceiveHdrID As String, ByRef AIssueHdrID As String) As Boolean
            Dim spRowID As String

            Dim dt As DataSet

            dt = CommonFxn.GetData("Select  pRowID,ArticleIssueHdrID,ItemID,ColorID,SizeID,Qty,SampleRqstHdrID,recDirty,recEnable From ArticleIssueDtl Where recEnable=1 And ArticleIssueHdrID='" & AIssueHdrID & "' ")

            If IsNothing(dt) Then Return False

            If dt.Tables(0).Rows.Count < 1 Then Return False

            For R = 0 To dt.Tables(0).Rows.Count - 1
                spRowID = CommonFxn.GenerateNewID("ArticleReceiveDtl")
                sQuery = "Insert Into ArticleReceiveDtl(pRowID,LocID,ArticleReceiveHdrID,ArticleIssueDtlID,ItemID,ColorID,SizeID,Qty,SampleRqstHdrID,recDirty,recEnable,recUser,recdt,recAddUser,recAdddt)"
                sQuery &= "Values('" & spRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & AReceiveHdrID & "',"
                sQuery &= "'" & Trim(dt.Tables(0).Rows(R).Item("pRowID")) & "','" & Trim(dt.Tables(0).Rows(R).Item("ItemID")) & "','" & Trim(dt.Tables(0).Rows(R).Item("ColorID")) & "',"
                sQuery &= "'" & Trim(dt.Tables(0).Rows(R).Item("SizeID")) & "'," & Val(dt.Tables(0).Rows(R).Item("Qty")) & ",'" & Trim(dt.Tables(0).Rows(R).Item("SampleRqstHdrID")) & "',"
                sQuery &= "1,1,'" & CommonFxn.User.ID & "',GetDate(),'" & CommonFxn.User.ID & "',GetDate())"
                If CommonFxn.ExecuteQuery(sQuery, spRowID, "Insertion", "ArticleReceiveDtl") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return False
                End If
            Next


          
            
            Return True
        End Function

        Public Function UpdateStatus(ByVal strVPOID As String, ByVal strStatus As String, ByVal strCancelReason As String) As Boolean
            Dim arrCancelReason() As String
            POFxn = New POClass(CommonFxn)

            'DataBase Connect-----------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Return False
            End If
            If iPageType > 0 Then
                sQuery = " Update ArticleReceiveHdr Set Status = '" & strStatus & "', "
            Else
                sQuery = " Update ArticleIssueHdr Set Status = '" & strStatus & "', "
            End If


            'If PO Cancel Then Excute
            If Val(strStatus) = 50 Then
                arrCancelReason = strCancelReason.Split("|")
                sQuery &= " CancelID = " & IIf(Trim(arrCancelReason(0)) = "", "null", "'" & Trim(arrCancelReason(0)) & "'") & ", " & _
                    " CancelReason = '" & Replace(Trim(arrCancelReason(1)), "'", "''") & "', "
            End If
            'If PO Cancel Then Excute

            sQuery &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Cannot Update Status!")
                Return False
            End If

            CommonFxn.ExecuteQuery("Commit Tran")

            'Insert Log
            If Val(strStatus) = 20 Or Val(strStatus) = 50 Or Val(strStatus) = 65 Then
                POFxn.InsertModLog(IIf(Val(strStatus) = 50, "027", IIf(Val(strStatus) = 20, "029", "028")), strVPOID, "ArticleIssueHdr", strDescr & " Status changed to " & IIf(Val(strStatus) = 50, "Cancelled", IIf(Val(strStatus) = 20, "On Hold", "Closed")))
            End If
            'Insert Log

            Return True
        End Function
#End Region

#Region "GetData"
        Private Function GetHeaderValue() As Boolean
            GetHeaderValue = False
            GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyID", cboCompany.SelectedValue, GetHeaderValue)
            GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AssoType", cboAssociateType.SelectedValue, GetHeaderValue)
            GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AssoHdrID", Trim(Request("hdAssoTypeID")), GetHeaderValue)
            GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AssoHdrDS", Trim(Request("txtAssoTypeDS")), GetHeaderValue)
            GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IsReturnable", Val(Request("hdIsReturnable")), GetHeaderValue)
            GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Purpose", cboPurpose.SelectedValue, GetHeaderValue)
            GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IIVArticleNo", Trim(Request("txtIIArticleNo")), GetHeaderValue)
            GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ArticleDate", Trim(Request("hdArticleDate")), GetHeaderValue, "D")

            GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "NameOfRep", Trim(Request("TxtNameOfRep")), GetHeaderValue)

            GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AssoContactID", Trim(Request("hdAssoTypeContactID")), GetHeaderValue)
            If iPageType > 0 Then
                GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ArticleIssueHdrID", Trim(Request("hdIssueID")), GetHeaderValue)
            End If
            GetHeaderValue = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Trim(Request("txtRemarks")), GetHeaderValue)

            Return True
        End Function

        Private Function GetDetailValue() As Boolean
            Dim sData, sMainArray(), sSubArray() As String
            Dim dr(), Ndr As DataRow
            GetDetailValue = False
            sData = Trim(Request("hdItemSave"))

            If sData = "" Then Return False
            sMainArray = sData.Split("|")
            If sMainArray.Length < 1 Then Return False

            For MLoop = 0 To sMainArray.Length - 1
                sSubArray = sMainArray(MLoop).Split("~")
                If sMainArray(MLoop) = "" Then Continue For

                If sSubArray.Length > 7 Then
                    dr = dtDtl.Select("pRowID='" & sSubArray(1) & "'")
                    If dr.Length < 1 Then
                        Ndr = dtDtl.NewRow()
                        Ndr("pRowID") = "N"
                        Ndr("ItemID") = Trim(sSubArray(2))
                        Ndr("ColorID") = Trim(sSubArray(5))
                        Ndr("SizeID") = Trim(sSubArray(6))
                        Ndr("Qty") = Val(sSubArray(7))
                        Ndr("SampleRqstHdrID") = Trim(sSubArray(8))
                        Ndr("recDirty") = Val(sSubArray(0))
                        Ndr("recEnable") = Val(sSubArray(0))
                        dtDtl.Rows.Add(Ndr)
                        GetDetailValue = True
                    Else
                        dr(0).Item("ItemID") = Trim(sSubArray(2))
                        dr(0).Item("ColorID") = Trim(sSubArray(5))
                        dr(0).Item("SizeID") = Trim(sSubArray(6))
                        dr(0).Item("Qty") = Val(sSubArray(7))
                        dr(0).Item("SampleRqstHdrID") = Trim(sSubArray(8))
                        dr(0).Item("recEnable") = Val(sSubArray(0))
                        GetDetailValue = True
                    End If

                End If

            Next

            Return GetDetailValue
        End Function
#End Region

#Region "HTML Data"
        Public Sub DisplayHTML()
            If intMode < 1 Then Exit Sub
            Dim sConfigName As String = "ARTICLEDETAIL" & strMainID
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sConfigName)

            Response.Write("<table id='TARTICLE' name='TARTICLE' width='100%' cellspacing='0' cellpadding='0' border='0' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "'>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='3' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
           " onclick='ShowTree(" & Chr(34) & sConfigName & Chr(34) & ", true)' " & _
           " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                   & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
           " name='exImg" & sConfigName & "' id='exImg" & sConfigName & "' />")

            Response.Write("&nbsp;<a id='a" & sConfigName & "' name='a" & sConfigName & "' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & sConfigName & Chr(34) & ", true)'>")
            Response.Write("Article Item Detail</a>")
            Response.Write("</td>")


            Response.Write("<td colspan='3' align='right' class='BorderTopSilver'>&nbsp;")

            If Val(sStatus) = 0 And iPageType < 1 Then Response.Write("<a class='AncHomePage XXSmall Bold' onclick=javascript:jsOpenHelp(" & Chr(34) & "234" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "hdItemHelp" & Chr(34) & "," & Chr(34) & "btnItemSelected" & Chr(34) & ") >&nbsp;Add Item</a>&nbsp;&nbsp;")
            Response.Write("<input type='hidden' value='' id='hdItemHelp' name='hdItemHelp' />")
            Response.Write("<input type='hidden' value='' id='hdItemSave' name='hdItemSave' />")
            Response.Write("<input type='button' name='btnItemSelected' id='btnItemSelected' " _
                          & " onclick='AddItemHelp()' style='width:0px;height:0px;visibility:hidden;' />")
          

            Response.Write("</td>")
            Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")
            Response.Write("</tr>")


            Response.Write("<tr id='ex" & sConfigName & "' name='ex" & sConfigName & "' " _
                         & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='7' align='center' valign='top' class='BorderRightSilver' >")

            Response.Write("<table Id='TBL_ARTICLE' name='TBL_ARTICLE' width='100%' cellspacing='0' cellpadding='0' border='0'></table>")

            Response.Write("</td>")
            Response.Write("</tr>")




            Response.Write("<tr><td colspan='7' class='BorderTopSilver'></td></tr>")
            Response.Write("</table>")
        End Sub
        Public Sub DisplayRemarks()
            If intMode < 1 Then Exit Sub
            Dim sConfig As String = "ARTICLEREMARK" & strMainID
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sConfig)
            Response.Write("<table name='exHdr" & sConfig & "' id='exHdr" & sConfig & "' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & sConfig & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImg" & sConfig & "' id='exImg" & sConfig & "' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Items' name='Items' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & sConfig & Chr(34) & ")'>")
            Response.Write("Remarks</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='ex" & sConfig & "' name='ex" & sConfig & "' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")


            Response.Write("<textarea id='txtRemarks' PlaceHolder='Enter Remark' name='txtRemarks' TabIndex='189' rows='5' class='inputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "&#039;") & "</textarea>")


            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region "Common Function"
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region "Ajax Method"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetAssoContactData(ByVal AssoType As String, ByVal AssoTypeID As String) As String
            Dim dt As DataTable
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            dt = FrontObject.FillAssociateContact(AssoType, AssoTypeID, "[Not Selected]")
            GetAssoContactData = ""
            If dt.Rows.Count > 0 Then
                For D = 0 To dt.Rows.Count - 1
                    GetAssoContactData &= IIf(GetAssoContactData <> "", "|", "") & FrontObject.FixJSText(Trim(dt.Rows(D).Item("DisplayName"))) & "~" & Trim(dt.Rows(D).Item("pRowID"))
                Next
            End If
            Return GetAssoContactData
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetItemDetail(ByVal sItemID As String) As String
            Dim strItemString, strQry As String
            Dim dsItem As DataSet
            strQry = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Trim(sItemID) = "" Then Return ""

            strQry = "Select pRowID As ItemID, Left(ItemNo,2) + Convert(varchar,Convert(int,Substring(ItemNo,3,8))) as Item_Code,  "
            strQry &= "IntroCode As Item_Ref_No, LTRIM(RTRIM(ItemDescr)) As Item_Description,isnull(GenMst.NumVal1,0) As NumVal1, isnull(GenMst.NumVal2,0) As NumVal2,  "
            strQry &= "isnull(GenMst.NumVal3,0) As NumVal3 , ItemMst.ProdID From ItemMst "
            strQry &= "Left Join GenMst on GenMst.pGenRowID = ItemMst.ProdID And GenID = '035' "
            strQry &= "Where pRowID='" & sItemID & "' "

            dsItem = CommonFxn.GetData(strQry)
            If IsNothing(dsItem) OrElse dsItem.Tables.Count < 1 Then Return ""

            strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemID")) '0 Index For MaterialID
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("Item_Code")) '1 Material ID
            strItemString &= "|" & FrontObject.FixJSText(Trim(dsItem.Tables(0).Rows(0).Item("Item_Description"))) '2 Material Name
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("NumVal1")) '6 Index for Is Set
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("NumVal2")) '7 Index for Color Applicable
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("NumVal3")) '7 Index for size Applicable

            Return strItemString
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetArticleIssueDtl(ByVal sItemID As String) As String
            Dim strItemString, strQry As String
            Dim dsItem As DataSet
            strQry = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Trim(sItemID) = "" Then Return ""

            strQry = "Select AIH.pRowID,AIH.LocID,Isnull(AIH.IIVArticleNo,'') As IIVArticleNo,Isnull(AIH.ArticleSrNo,0) As ArticleSrNo,Isnull(AIH.CompanyID,'') As CompanyID,AIH.AssoType,AIH.AssoHdrID,Isnull(AIH.AssoContactID,'') As AssoContactID,AIH.ArticleDate," & _
                     "AIH.Purpose,AIH.IsReturnable,AIH.Status,Isnull(AIH.CancelID,'') As CancelID,Isnull(AIH.CancelReason,'') As CancelReason,Isnull(AIH.Remarks,'') As Remarks," & _
                     "AIH.recDirty,AIH.recEnable,AIH.recUser,AIH.recdt,AIH.recAddUser,AIH.recAdddt,Isnull(Asso.DisplayName,'') As AssoHdrDS," & _
                     "ISNULL(Addum.UserName,'') As recAddUserName, ISNULL(um.UserName,'') As recUserName,'' As ArticleIssueHdrID,'' As ArticleIssueHdrDS " & _
                     "from ArticleIssueHdr AIH " & _
                     "Left Join UserMaster um On um.pUserID = AIH.recUser " & _
                     "Left Join UserMaster Addum On Addum.pUserID = AIH.recAddUser " & _
                     "Left JOIN AssoHeader Asso On Asso.pRowID = AIH.AssoHdrID " & _
                     "Where AIH.pRowID='" & sItemID & "' "

            dsItem = CommonFxn.GetData(strQry)

            If IsNothing(dsItem) OrElse dsItem.Tables.Count < 1 Then Return ""

            strItemString = Trim(dsItem.Tables(0).Rows(0).Item("pRowID")) '0 Index For ID
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("IIVArticleNo")) '1 Material ID
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("CompanyID")) '2 Index for Color Applicable
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("Purpose")) '3 Index for Color Applicable
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("AssoHdrID")) '4 Index for size Applicable
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("AssoHdrDS")) '5 Index for size Applicable
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("AssoContactID")) '6 Index for size Applicable
            Return strItemString
        End Function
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
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/BuyerEaseBH.ArticleEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJSX", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScriptsX.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("ArticleEntryJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Sampling/Article/ArticleEntryJS.js")

            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('ArticleEntry', ArticleEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '' ----------------------------------------------------------------------

            Dim sCPersonArray As String = ""
            If intMode > 0 Then
                sQuery = "Select ac.DisplayName As Descr, ac.pRowID As ID, 1 as recType From AssoContact ac where ac.recEnable=1 And ac.AssoMainID ='" & sAssociateTypeID & "'  And ac.AssoID  = '" & sAssociateID & "' "
                sQuery &= " UNION Select '[Not Selected]' As Descr, '' As ID, 0 as recType  Order By recType, DisplayName  "
                sCPersonArray = FrontObject.GetDataTableToString(sQuery)
            End If
            

            sbScript.Append(" SetPageParam(" & iPageType & "," & IIf(CommonFxn.CodeGenerationLogic.IsFeedable(strMainID), 1, 0) & "," & iReadonlyMode & ",'" & sCPersonArray & "','" & sAssoContactID & "'); ")
            ''----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            Dim SmpHdrID As String
            For D = 0 To dtDtl.Rows.Count - 1

                SmpHdrID = FrontObject.removeZeros(dtDtl.Rows(D).Item("SampleRqstHdrID"), 3)

                sbScript.Append(" AddItem('" & dtDtl.Rows(D).Item("pRowID") & "', ")
                sbScript.Append("'" & Trim(dtDtl.Rows(D).Item("ItemID")) & "'," & Val(dtDtl.Rows(D).Item("NumVal2")) & ",")
                sbScript.Append("" & Val(dtDtl.Rows(D).Item("NumVal3")) & ",'" & FrontObject.FixJSText(dtDtl.Rows(D).Item("Item_Code")) & "',")
                sbScript.Append("'" & FrontObject.FixJSText(dtDtl.Rows(D).Item("Item_Description")) & "','" & dtDtl.Rows(D).Item("ColorID") & "',")
                sbScript.Append("'" & dtDtl.Rows(D).Item("ColorDS") & "','" & dtDtl.Rows(D).Item("SizeID") & "',")
                sbScript.Append("" & Val(dtDtl.Rows(D).Item("Qty")) & ",'" & dtDtl.Rows(D).Item("SampleRqstHdrID") & "',")
                sbScript.Append("'" & SmpHdrID & "','" & Val(dtDtl.Rows(D).Item("recEnable")) & "'")
                sbScript.Append(");")
            Next


            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------



            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
