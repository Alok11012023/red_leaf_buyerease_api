Namespace BuyerEaseBH

    Partial Class InvoiceVPOHelp
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DataSet As New DataSet
        Public dtInvHdr, dtPODtl As DataTable

        Public strOptionID, strInvoiceID, strParamText, strParamString, arrParamString(), strCaptionConfigPrefix, strValue, strVendorID, strCompanyID, strVPOTypeID, strProcessID As String
        Public intPageSize, intDtFormat, intShipperMode, intSelectedPage, intTotalPages As Integer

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
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strInvoiceID = Trim(Request("InvoiceID"))
            strVendorID = Trim(Request("VendorID"))
            strCompanyID = Trim(Request("CompanyID"))
            strVPOTypeID = Trim(Request("VPOTypeID"))
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' -- Advance Search String -------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' --------------------------------------------------------------

            If Not GetInvoiceHeader() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------
            dtPODtl = FillDetail()
            Me.Title = "PO Item Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Load Invoice Header "
        Private Function GetInvoiceHeader() As Boolean
            Dim strQry As String
            Dim drTemp As DataRow

            ' -------- Load Header ---------------------------------------------
            strQry = " Select ISNULL(InvHdr.pRowID, '') As pRowID, ISNULL(InvHdr.InvoiceNo,'') As InvoiceNo, ISNULL(InvHdr.InvoiceDate,'') As InvoiceDate, ISNULL(InvHdr.OrderType, '') As OrderType,  " & _
                     " (Case When InvHdr.OrderType = '01' Then 'Supplier Purchase Order' When InvHdr.OrderType = '11' Then 'Process Order' When InvHdr.OrderType = '31' Then 'Jobworker Order' When InvHdr.OrderType = '36' Then 'Internal JobWorker Order' End) As AssoTypeDescr, " & _
                     " ISNULL(InvHdr.VendorID,'') As VendorID, ISNULL(v.DisplayName,'') As VendorName, ISNULL(InvHdr.CompanyID,'') As CompanyID, " & _
                     " ISNULL(Co.DisplayName,'') As CompanyName, ISNULL(InvHdr.Status, '') As Status, ISNULL(InvHdr.VPOID, '') As VPOID,Isnull(ProcessID,'') As ProcessID,ISNULL(gmProc.MainDescr,'') As ProcessDescr " & _
                     " From VPOInvoiceHdr InvHdr " & _
                     " Inner JOIN AssoHeader v on v.pRowID = InvHdr.VendorID " & _
                     " Left JOIN AssoHeader co on co.pRowID = InvHdr.CompanyID " & _
                     " " & IIf(strVPOTypeID = "31" Or strVPOTypeID = "36", "Left Join GenMst gmProc On gmProc.pGenRowID = InvHdr.ProcessID And GenID = '045' And numVal3 = 3", "Left Join GenMst gmProc On gmProc.pGenRowID = InvHdr.ProcessID And GenID = '045' And numVal3 = 8") & "  " & _
                     " Where InvHdr.pRowID = '" & strInvoiceID & "'"
            DataSet = CommonFxn.GetData(strQry)
            dtInvHdr = DataSet.Tables(0)
            ' ------------------------------------------------------------------

            ' -------- Load Dummy Invoice Header -------------------------------
            If dtInvHdr.Rows.Count < 1 Then
                drTemp = dtInvHdr.NewRow()
                drTemp("pRowID") = "" : drTemp("InvoiceNo") = "" : drTemp("InvoiceDate") = DBNull.Value
                drTemp("Status") = "00"
                drTemp("VendorID") = "" : drTemp("VendorName") = ""
                drTemp("CompanyID") = "" : drTemp("CompanyName") = ""
                drTemp("ProcessID") = "" : drTemp("ProcessDescr") = ""
                drTemp("CompanyID") = FrontObject.RetrieveInfo("AssoHeader", "pRowID = '" & Trim(CommonFxn.User.ContactID) & "'", "DisplayName")
                drTemp("VendorID") = FrontObject.RetrieveInfo("AssoHeader", "pRowID = '" & Trim(CommonFxn.User.ContactID) & "'", "DisplayName")

                dtInvHdr.Rows.Add(drTemp)
            End If
            ' ------------------------------------------------------------------
            strInvoiceID = dtInvHdr.Rows(0).Item("pRowID")
            strProcessID = dtInvHdr.Rows(0).Item("ProcessID")
            Return True
        End Function
#End Region
#Region " Load & Display VPO Data "
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry As String
            If strVPOTypeID <> "41" Then

                If strVPOTypeID = "01" Then
                    strQry = "Select VPOItemDtlID,VPOHdrID,VendorID,ItemID,ItemPrice,OrderQty,ISNULL(ShippedQty,0) As ShippedQty,ISNULL(AcceptedQty,0) As ActualReceived,(ISNULL(AcceptedQty,0)-ISNULL(ShippedQty,0)) As AcceptedQty,ISNULL(IIVPONo,'') As IIVPONo, ISNULL(ItemNo,'') As ItemNo, ISNULL(ItemDescr,'') As ItemDescr from ( "
                    strQry &= "Select ISNULL(VIDtl.pRowID,'') As VPOItemDtlID, ISNULL(VIDtl.VPOHdrID,'') As VPOHdrID,VPO.VendorID,ISNULL(VIDtl.ItemID,'') As ItemID,ISNULL(VIDtl.ShippedQty,0) As ShippedQty, "
                    strQry &= "ISNULL(VPO.IIVPONo,'') As IIVPONo, ISNULL(MM.ItemNo,'') As ItemNo, ISNULL(MM.ItemDescr,'') As ItemDescr, "
                    strQry &= "ISNULL(VIDtl.ItemPrice,'') As ItemPrice,VPO.Status,Isnull(VPO.ApprovalStatus,0) As ApprovalStatus,ISNULL(VIDtl.OrderQty,0) As OrderQty,Sum(ISNULL((CPODtl.AcceptedQty),0)) As AcceptedQty "
                    strQry &= "From VPOHdr VPO   "
                    strQry &= "Inner Join VPOItemDtl VIDtl On VIDtl.VPOHdrID = VPO.pRowID "
                    strQry &= "Inner Join ChallanPODtl CPODtl On CPODtl.VPOItemDtlID = VIDtl.pRowID "
                    strQry &= "Inner Join ChallanDtl CDtl On CDtl.pRowID = CPODtl.ChallanDtlID "
                    strQry &= "Inner Join ChallanHdr CHdr On CHdr.pRowID = CDtl.ChallanHdrID "
                    strQry &= "Left Join vwMaterialMst MM On MM.pRowID = VIDtl.ItemID "
                    strQry &= "Where 1=1 And CHdr.Status='70' And VPOTypeID='" & strVPOTypeID & "' And VPO.VendorID = '" & strVendorID & "' And VPO.CompanyID = '" & strCompanyID & "' "
                    'strQry &= " And Isnull(VIDtl.OrderQty,0) > ISNULL((Select Sum(ISNULL(dtl.InvoiceQty,0)) From VPOInvoicePODtl dtl Where dtl.VPOHdrID = VPO.pRowID And dtl.VPOItemDtlID = VIDtl.pRowID And dtl.recEnable = 1),0) "
                    strQry &= " And Isnull(VIDtl.OrderQty,0) > ISNULL(VIDtl.ShippedQty,0) "
                    strQry &= "Group By ISNULL(VIDtl.pRowID,''),ISNULL(VIDtl.VPOHdrID,''),VPO.VendorID,ISNULL(VIDtl.ItemID,''),ISNULL(VIDtl.ShippedQty,0),ISNULL(VPO.IIVPONo,''), ISNULL(MM.ItemNo,''), ISNULL(MM.ItemDescr,''),ISNULL(VIDtl.ItemPrice,''),VPO.Status,Isnull(VPO.ApprovalStatus,0),ISNULL(VIDtl.OrderQty,0) "
                    strQry &= ") As T Where  (ISNULL((AcceptedQty),0)-ISNULL((ShippedQty),0)) > 0  And Status =(Case When Isnull(ApprovalStatus,0)=2 Then '70' Else '20' End) And Isnull(ApprovalStatus,0)>0 "
                    'strQry &= " And VPOItemDtlID Not In (Select VPOItemDTLID from VPOInvoicePODtl Where recEnable=1 And  Isnull(VPOItemDTLID,'')<>'' And InvoiceHDRID='" & Trim(strInvoiceID) & "')"
                    strQry &= ""
                    strQry &= "Order By VPOHdrID "
                ElseIf strVPOTypeID = "11" Then
                    strQry = "Select "
                    strQry &= "VDTL_RowID As VPOItemDtlID,VPOHDRID,VPO.VendorID,ItemID,PR_Rate As ItemPrice,OrderQty,ShippedQty,ISNULL(AcceptedQty,0) As ActualReceived,(ISNULL(AcceptedQty,0)-ISNULL(ShippedQty,0)) As AcceptedQty, "
                    strQry &= "IIVPONo,Isnull(Mat.ItemNo,'') As ItemNo,Isnull(Mat.ItemDescr,'') As ItemDescr,Isnull(RMat.ItemNo,'') As RItemNo,Isnull(RMat.ItemDescr,'') As RItemDescr, "
                    strQry &= "VPO.PR_RowID,VPO.ProcessID,ISNULL(gmProc.MainDescr,'') As ProcessDescr "
                    strQry &= "From ( "
                    strQry &= "Select VDTL.VPOHDRID,VPO.VPODate,VPO.VendorID,VPO.CompanyID,VDTL.pRowID As VDTL_RowID,Isnull(VDTL.OrderQty,0) As OrderQty,Isnull(PR.ShippedQty,0) As ShippedQty,VDTL.ItemID,VPO.IIVPONo, "
                    strQry &= "RM.RMaterialID,PR.ProcessID,PR.pRowID As PR_RowID,Isnull(PR.Rate,0) As PR_Rate,Sum(Isnull(CPDtl.AcceptedQty,0)) As AcceptedQty  "
                    strQry &= "from VPOItemProcess PR "
                    strQry &= "Inner Join VPORawMaterial RM on RM.pRowID=PR.VPORawMatID "
                    strQry &= "Inner Join VPOItemDtl VDTL on VDTL.pRowID=RM.VPOItemDtlID "
                    strQry &= "Inner Join VPOHDR VPO on VPO.pRowID=VDTL.VPOHDRID "
                    strQry &= "Inner Join  ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=VDTL.pRowID  "
                    strQry &= " Inner Join  ChallanDtl CDtl on CDtl.pRowID=Isnull(CPDtl.ChallanDtlID,'') Inner Join  Challanhdr CHdr on CHdr.pRowID=Isnull(CDtl.ChallanhdrID,'') "
                    strQry &= "Where CHdr.Status='70' And CHdr.TrxType='13' And CPDtl.recEnable=1 And PR.recEnable=1 And PR.recEnable=1 And VPO.VPOTypeID = " & strVPOTypeID & " And Isnull(VPO.ApprovalStatus,0)>0 And  "
                    strQry &= "VPO.Status=(Case When Isnull(ApprovalStatus,0)=1 Then '20' Else '70' End) And VPO.VendorID = '" & strVendorID & "' And VPO.CompanyID = '" & strCompanyID & "' "
                    'strQry &= " And Isnull(VDTL.OrderQty,0) > ISNULL((Select Sum(ISNULL(dtl.InvoiceQty,0)) From VPOInvoicePODtl dtl Where dtl.VPOHdrID = VPO.pRowID And dtl.VPOItemDtlID = VDTL.pRowID And dtl.recEnable = 1),0) "
                    strQry &= " And Isnull(VDTL.OrderQty,0) > Isnull(PR.ShippedQty,0) "
                    strQry &= "Group By VDTL.VPOHDRID,VPO.VPODate,VPO.VendorID,VPO.CompanyID,VDTL.pRowID,Isnull(VDTL.OrderQty,0),Isnull(PR.ShippedQty,0),VDTL.ItemID,VPO.IIVPONo, "
                    strQry &= "RM.RMaterialID,PR.ProcessID,PR.pRowID,PR.Rate,Isnull(VDTL.ShippedQty,0)   "
                    strQry &= "Having (Sum(Isnull(CPDtl.AcceptedQty,0))-Isnull(PR.ShippedQty,0))>0) As  VPO "
                    strQry &= "Inner Join GenMst gmProc On gmProc.pGenRowID = VPO.ProcessID And GenID = '045' And numVal3 = 8 "
                    strQry &= "Left Join  vWMaterialMst Mat on Mat.pRowID = VPO.ItemID Left Join  vWMaterialMst RMat on RMat.pRowID = VPO.RMaterialID  "
                    strQry &= " Where   ProcessID='" & strProcessID & "' /*And PR_RowID Not In ( "
                    strQry &= " Select VPOItemProcessID from VPOInvoicePODtl Where recEnable=1 And  Isnull(VPOItemProcessID,'')<>'' And InvoiceHDRID='" & Trim(strInvoiceID) & "' "
                    strQry &= ")*/"
                    strQry &= "Order By PR_RowID "
                ElseIf strVPOTypeID = "31" Or strVPOTypeID = "36" Then
                    strQry = "Select VPOMRPRefID As VPOItemDtlID,VPOHDRID,VPO.VendorID,ItemID,PR_Rate As ItemPrice,OrderQty,ShippedQty, "
                    strQry &= "ISNULL(AcceptedQty,0) As ActualReceived,(ISNULL(AcceptedQty,0)-ISNULL(ShippedQty,0)) As AcceptedQty,IIVPONo,Isnull(Mat.ItemNo,'') As ItemNo,Isnull(Mat.ItemDescr,'') As ItemDescr, "
                    strQry &= "MRPNO As RItemDescr,Isnull(MRPNO,'') As RItemNo,PR_RowID,VPO.PActivityID As ProcessID,ISNULL(Activity.MainDescr,'') As ProcessDescr "
                    strQry &= "From ( "
                    strQry &= "Select Ref.VPOHDRID,VPO.VPODate,VPO.VendorID,VPO.CompanyID,Ref.pRowID As VPOMRPRefID,Isnull(VOut.Qty,0) As OrderQty,Isnull(VOut.ShippedQty,0) As ShippedQty, "
                    strQry &= "VOut.MaterialID As ItemID,Isnull(VPO.IIVPONo,'') As IIVPONo,Isnull(CS.POMRPHdrID,'') As MRPNO,Isnull(VPO.PActivity,'') As PActivityID ,VOut.pRowID As PR_RowID, "
                    strQry &= "Isnull(Ref.Rate,0) As PR_Rate,Sum(Isnull(CPDtl.AcceptedQty,0)) As AcceptedQty  "
                    strQry &= "from VPOOutputMaterialDtl VOut  "
                    strQry &= "Inner Join VPOMRPRef Ref on Ref.pRowID=VOut.VPOMRPRefID "
                    strQry &= "Inner Join POMRPCostSheet CS on CS.pRowID=Ref.MRPCostSheetID  "
                    strQry &= "Inner Join VPOHDR VPO on VPO.pRowID=Ref.VPOHDRID  "
                    strQry &= "Inner Join  ChallanPODtl CPDtl on Isnull(CPDtl.VPOInputItemDtlID,'')=VOut.pRowID  "
                    strQry &= "Inner Join  ChallanDtl CDtl on CDtl.pRowID=Isnull(CPDtl.ChallanDtlID,'')  "
                    strQry &= "Inner Join  Challanhdr CHdr on CHdr.pRowID=Isnull(CDtl.ChallanhdrID,'')  "
                    strQry &= "Where CHdr.Status='70' And CPDtl.recEnable=1 And VOut.recEnable=1 And Ref.recEnable=1 And CHdr.TrxType='" & IIf(strVPOTypeID = "31", "14", "31") & "' "
                    strQry &= "And VPO.VPOTypeID = '" & strVPOTypeID & "' And Isnull(VPO.ApprovalStatus,0)>0 And  VPO.Status=(Case When Isnull(ApprovalStatus,0)=1 Then '20' Else '70' End)  And VPO.VendorID = '" & strVendorID & "' And VPO.CompanyID = '" & strCompanyID & "' "
                    'strQry &= " And Isnull(VOut.Qty,0) > ISNULL((Select Sum(ISNULL(dtl.InvoiceQty,0)) From VPOInvoicePODtl dtl Where dtl.VPOHdrID = VPO.pRowID And dtl.VPOItemDtlID = Ref.pRowID And dtl.recEnable = 1),0) "
                    strQry &= " And Isnull(VOut.Qty,0) > Isnull(VOut.ShippedQty,0) "
                    strQry &= "Group By Ref.VPOHDRID,VPO.VPODate,VPO.VendorID,VPO.CompanyID,Ref.pRowID,Isnull(VOut.Qty,0),Isnull(VOut.ShippedQty,0),VOut.MaterialID,Isnull(VPO.IIVPONo,''), "
                    strQry &= "Isnull(CS.POMRPHdrID,''),Isnull(VPO.PActivity,''),VOut.pRowID,Isnull(Ref.Rate,0) "
                    strQry &= "Having (Sum(Isnull(CPDtl.AcceptedQty,0))-Isnull(VOut.ShippedQty,0))>0 "
                    strQry &= ") As  VPO  "
                    strQry &= "Left Join GenMst Activity On Activity.pGenRowID = Isnull(VPO.PActivityID,'') And Activity.numVal3=3 And Activity.GenID='045' "
                    strQry &= "Left Join  ItemMst Mat on Mat.pRowID = VPO.ItemID  "
                    strQry &= "Where   PActivityID='" & strProcessID & "' /*And  "
                    strQry &= "PR_RowID Not In (Select VPOItemProcessID from VPOInvoicePODtl Where recEnable=1 And  Isnull(VPOItemProcessID,'')<>'' And InvoiceHDRID='" & Trim(strInvoiceID) & "' )*/ "
                    strQry &= "Order By PR_RowID  "
                Else
                    strQry = " Select ISNULL(VPO.pRowID, '') As VPOpRowID, ISNULL(VIDtl.pRowID,'') As VPOItemDtlID, ISNULL(VIDtl.VPOHdrID,'') As VPOHdrID, ISNULL(VIDtl.ItemID,'') As ItemID, " & _
                           " (ISNULL( VIDtl.OrderQty, 0)-ISNULL(VIDtl.ShippedQty, 0)) As OrderQty, " & _
                           " ISNULL(VIDtl.ItemPrice,0) As ItemPrice, ISNULL(VPO.pRowID,'') As VPOID, ISNULL(VPO.IIVPONo,'') As IIVPONo, ISNULL(MM.ItemNo,'') As ItemNo, ISNULL(MM.ItemDescr,'') As ItemDescr, " & _
                           " POItemStatus = (Case When VIDtl.Status > 0 Then VIDtl.Status Else Convert(int,VPO.status) End) " & _
                           " From VPOHdr VPO " & _
                           " Inner Join VPOItemDtl VIDtl On VIDtl.VPOHdrID = VPO.pRowID " & _
                           " Left Join vwMaterialMst MM On MM.pRowID = VIDtl.ItemID "
                    strQry &= IIf(strVPOTypeID <> "31" Or strVPOTypeID <> "36", " Inner Join ChallanPODtl CPODtl On CPODtl.VPOItemDtlID = VIDtl.pRowID ", " Inner Join ChallanPODtl CPODtl On CPODtl.VPOInputItemDtlID = VIDtl.pRowID ") & _
                          " Inner Join ChallanDtl CDtl On CDtl.pRowID = CPODtl.ChallanDtlID  " & _
                          " Inner Join ChallanHdr CHdr On CHdr.pRowID = CDtl.ChallanHdrID  " & _
                          " Where VPO.VPOTypeID = " & strVPOTypeID & " And VPO.Status =(Case When Isnull(ApprovalStatus,0)=2 Then '70' Else '20' End) And Isnull(ApprovalStatus,0)>0 And VPO.VendorID = '" & strVendorID & "' And VPO.CompanyID = '" & strCompanyID & "' And (ISNULL((VIDtl.OrderQty),0)-ISNULL((VIDtl.ShippedQty),0))>0 " & _
                          " And CHdr.ChallanRefNo <> '' And Isnull(CPODtl.AcceptedQty,0) > 0 "

                    ' -- PO Item not in This Invoice -----------------------------------
                    If Trim(strInvoiceID) <> "" Then
                        strQry &= " And VIDtl.pRowID not in (Select thisInv.VPOItemDtlID " & _
                            "               From VPOInvoicePODtl thisInv " & _
                            "               Where thisInv.InvoiceHdrID = '" & Trim(strInvoiceID) & "' " & _
                            "               And thisInv.VPOItemDtlID = VIDtl.pRowID)  "
                    End If
                    ' ------------------------------------------------------------------

                End If


                ' ------------------------------------------------------------------
                ' Quick Search
                If Trim(txtSearch.Value) <> "" Then
                    strQry &= " And ( VPO.IIVPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                        " Or VPO.pRowID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                        " Or VPO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 3), "'", "''") & "%' " & _
                        " Or MM.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                        " Or VIDtl.ItemID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                        " ) "
                End If
                '' ------------------------------------------------------------------
            Else
                strQry = " Select ISNULL(CHdr.pRowID, '') As VPOpRowID, ISNULL(CDtl.pRowID,'') As VPOItemDtlID, ISNULL(CDtl.ChallanHdrID,'') As VPOHdrID, ISNULL(CDtl.ItemID,'') As ItemID," & _
                        " ISNULL(CDtl.AcceptedQty,0) As OrderQty, ISNULL(CDtl.Rate,'') As ItemPrice, ISNULL(CHdr.pRowID,'') As VPOID, ISNULL(CHdr.ChallanNo,'') As IIVPONo, ISNULL(IM.ItemNo,'') As ItemNo," & _
                        " ISNULL(IM.ItemDescr,'') As ItemDescr,ISNULL(CDtl.AcceptedQty,0) AcceptedQty " & _
                        " From ChallanHdr CHdr " & _
                        " Inner Join ChallanDtl CDtl On CDtl.ChallanHdrID = CHdr.pRowID  " & _
                        " Inner Join ItemMst IM On IM.pRowID = CDtl.ItemID" & _
                        " Where CHdr.VendorID = '" & strVendorID & "' And CHdr.Status = '70' "

                ' -- PO Item not in This Invoice -----------------------------------
                If Trim(strInvoiceID) <> "" Then
                    strQry &= " And CDtl.pRowID not in (Select thisInv.VPOItemDtlID " & _
                        "               From VPOInvoicePODtl thisInv " & _
                        "               Where thisInv.InvoiceHdrID = '" & Trim(strInvoiceID) & "' " & _
                        "               And thisInv.VPOItemDtlID = CDtl.pRowID)  "
                End If
                ' ------------------------------------------------------------------

                ' ------------------------------------------------------------------
                ' Quick Search
                If Trim(txtSearch.Value) <> "" Then
                    strQry &= " And ( CHdr.ChallanNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                        " Or Chdr.pRowID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                        " Or CHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 3), "'", "''") & "%' " & _
                        " Or IM.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                        " Or CDtl.ItemID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                        " ) "
                End If
            End If
            '' == Advance Search ============================================================================
            '' -- Period ----------------------------------------------
            'Select Case Val(arrParamString(24))
            '    Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
            '        strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
            '        strQry &= " And PO." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '            " And DateAdd(d, -1, PO." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            '    Case 11, 12, 13, 14, 15, 17, 18
            '        If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
            '            strValue = "ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt)"
            '        ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
            '            strValue = "ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt))"
            '        ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
            '            strValue = "ISNULL(Hdr.ExtendedDt,Hdr.ConfirmDelDt)"
            '        ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
            '            strValue = "Hdr.ExtendedDt"
            '        ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
            '            strValue = "Hdr.ExFactory"
            '        ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
            '            strValue = "Hdr.ConfirmDelDt"
            '        Else                                        ' 11 - Delivery Date
            '            strValue = "Hdr.DeliveryDt"
            '        End If
            '        strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '            "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            '    Case 30, 31, 32, 33, 56, 51, 52, 53 ' Activity Target/Actual: 30/56 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
            '        strValue = IIf(Val(arrParamString(24)) < 50, "POTnA.EstimatedDt", "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)")
            '        If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
            '            strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
            '        ElseIf InStr("--32--53--", Val(arrParamString(24))) > 0 Then
            '            strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
            '        ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
            '            strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
            '        Else
            '            strValue1 = ""
            '        End If

            '        strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            '            "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            '            "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
            '            "       And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '            "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
            '            "       " & strValue1 & " " & _
            '            "   ) "

            '    Case Else       ' ALL
            '        ' DO Nothing
            'End Select
            '' -- End - Period ----------------------------------------

            '' -- Order Type ------------------------------------------
            'If Val(arrParamString(25)) > 0 Then strQry &= " and PO.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            '' -- End - Order Type ------------------------------------

            '' -- Order Status ----------------------------------------
            'Select Case Val(arrParamString(26))
            '    Case 0                  ' 0 - Open
            '        strQry &= " And ( Convert(int,PO.Status) in (0,20) And ISNULL(Hdr.Status,0) in (0,20) ) "

            '    Case 20                 ' 20 - On Hold
            '        strQry &= " And ( (Convert(int,PO.Status) = 20 And ISNULL(Hdr.Status,0) in (0,20) ) Or (Convert(int,PO.Status) in (0,20) And ISNULL(Hdr.Status,0) = 20) ) "

            '    Case 50                  ' 50 - Cancelled
            '        strQry &= " And ((Convert(int,PO.Status) = 50 And ISNULL(Hdr.Status,0) <> 65) Or ISNULL(Hdr.Status,0) = 50) "

            '    Case 65                  ' 65 - Closed
            '        strQry &= " And ( (Convert(int,PO.Status) = 65 And ISNULL(Hdr.Status,0) <> 50) Or ISNULL(Hdr.Status,0) = 65) "

            '    Case 41        ' 41 - T & A not made
            '        strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            '            "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
            '            "       And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
            '            "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
            '            "   ) "

            '    Case 50, 51, 52, 53                     ' Activity Not done: 50 - Any Activity; 51 - Inline; 52 - Mid; 53 - Final
            '        If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
            '            strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
            '        ElseIf InStr("--32--53--", Val(arrParamString(24))) > 0 Then
            '            strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
            '        ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
            '            strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
            '        Else
            '            strValue1 = ""
            '        End If

            '        strQry &= " And Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            '            "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            '            "   Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
            '            "       And POTnA.ActualDt is null " & _
            '            "       " & strValue1 & " " & _
            '            "   ) "

            '    Case 78        ' 78 - Intial Consolidation not done
            '        strQry &= " And Hdr.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
            '            "                   Where vslItm.POItemHdrRowID = Hdr.pRowID) "

            '    Case Else       ' ALL
            '        ' DO Nothing
            'End Select
            '' -- End - Order Status ----------------------------------

            '' -- PO Level --------------------------------------------
            'If Trim(arrParamString(27)) <> "" Then
            '    strQry &= " And PO.POLevelID = '" & Trim(arrParamString(27)) & "' "
            'End If
            '' -- End - PO Level --------------------------------------

            '' -- Search ----------------------------------------------
            'If Trim(arrParamString(46)) <> "" Then
            '    strValue = Trim(arrParamString(46))
            '    Select Case Val(arrParamString(30))
            '        Case 11             ' 11 - PO
            '            strQry &= " And (PO.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or PO.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or PO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or PO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
            '                " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "   ) "

            '        Case 12             ' 12 - Customer
            '            strQry &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " ) "

            '        Case 13             ' 13 - Vendor
            '            strQry &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "   ) "

            '        Case 14             ' 14 - Team
            '            strQry &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "   ) "

            '        Case 21             ' 21 - Item
            '            strQry &= " And ( Hdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            '                "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            '                "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
            '                "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
            '                "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
            '                "           Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
            '                "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
            '                "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "                   ) " & _
            '                "           ) " & _
            '                "   ) "
            '        Case 22             ' 22 - Voyage
            '            strQry &= " And ( Hdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "   ) "

            '        Case Else           ' ALL
            '            strQry &= " And (PO.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or PO.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or PO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or PO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
            '                " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            '                "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            '                "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
            '                "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
            '                "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
            '                "           Where POItemDtl.POItemHdrID = Hdr.pRowID " & _
            '                "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
            '                "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                "                   ) " & _
            '                "           ) " & _
            '                " Or Hdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
            '                " Or GenColor.MainDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
            '                "   ) "
            '    End Select
            'End If
            '' -- End - Search ----------------------------------------

            '' -- Selection Criteria ----------------------------------
            '' Customer; Buyer; Department; Customer Country
            'strQry &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, PO.POType) < 50 Then ISNULL(PO.CustomerID,'') Else ISNULL(PO.CompanyID,'') End)", Trim(arrParamString(81)))
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.BuyerID", Trim(arrParamString(83)))
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.DeptID", Trim(arrParamString(84)))
            'strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "(Case When Convert(int, PO.POType) < 50 Then ISNULL(PO.CustomerID,'') Else ISNULL(PO.CompanyID,'') End) " & _
            '    " in (Select aAddr.AssoID From AssoAddress aAddr " & _
            '    " Where aAddr.AssoID = PO.CustomerID And aAddr.AddrType = '01' ##WHERE## )")

            '' Vendor; Vendor Contact; Vendor Country
            'strQry &= FrontObject.GetMultiSelectionHelp("(Case When Convert(int, PO.POType) < 20 Or Convert(int, PO.POType) > 50 Then ISNULL(PO.VendorID,'') Else ISNULL(PO.CompanyID,'') End)", Trim(arrParamString(82)))
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.MerchID", Trim(arrParamString(86)))
            'strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "(Case When Convert(int, PO.POType) < 20 Or Convert(int, PO.POType) > 50 Then ISNULL(PO.VendorID,'') Else ISNULL(PO.CompanyID,'') End) " & _
            '    " in (Select aAddr.AssoID From AssoAddress aAddr " & _
            '    " Where aAddr.AssoID = PO.VendorID And aAddr.AddrType = '01' ##WHERE## )")

            '' Product Category
            'strQry &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(88)), " Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            '    " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            '    " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            '    " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            '    " Where POItemDtl.POItemHdrID = Hdr.pRowID  ##WHERE## )")

            '' Product
            'strQry &= FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(89)), "Hdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            '    " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            '    " Where POItemDtl.POItemHdrID = Hdr.pRowID ##WHERE## )")

            '' Team; MR; QR; LR; QPA
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.TeamID", Trim(arrParamString(90)))
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.MRTeam", Trim(arrParamString(91)))
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.QRID", Trim(arrParamString(92)))
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.LRID", Trim(arrParamString(93)))
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.QPAID", Trim(arrParamString(94)))

            '' Season; Currency; Price Term; Payment Term; Shipment Term
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.SeasonID", Trim(arrParamString(95)))
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.CurrencyID", Trim(arrParamString(96)))
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.PriceTermID", Trim(arrParamString(97)))
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.PaymentID", Trim(arrParamString(98)))
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.ShipmentTerms", Trim(arrParamString(99)))

            '' Ship Via
            'strQry &= FrontObject.GetMultiSelectionHelp("Hdr.ShipModeID", Trim(arrParamString(100)))
            'strQry &= FrontObject.GetMultiSelectionHelp("Hdr.PortOfLoadingID", Trim(arrParamString(101)))
            'strQry &= FrontObject.GetMultiSelectionHelp("Hdr.PortOfDischargeID", Trim(arrParamString(102)))

            '' Project Name
            'strQry &= FrontObject.GetMultiSelectionHelp("PO.ProjectName", Trim(arrParamString(103)))
            '' -- End - Selection Criteria ----------------------------
            '' == End - Advance Search ======================================================================

            '' --- To Load POs having Balance Qty to Ship ----------------
            'strQry = " Select tbl.POID, tbl.POTypeID, tbl.PONO, tbl.IIPONo, tbl.ReciptDate, tbl.BuyerPODt, " & _
            '    " tbl.POLevelDescr, tbl.ProjectNameDescr, tbl.POCategoryDescr, tbl.POColorID, " & _
            '    " tbl.DeliveryDt, tbl.ConfirmDelDt, tbl.ShipTargetDt, tbl.ExFactory, tbl.ExtendedDt, tbl.InDCDate, tbl.InStoreDate, " & _
            '    " tbl.NoOfExtension, tbl.LatestDelDt, tbl.ETD, " & _
            '    " tbl.POStatus, tbl.ItemStatus, tbl.OrderType, tbl.POItemStatus, " & _
            '    " tbl.SetItemID, tbl.ItemSet,tbl.ItemNo, tbl.POHdrRowID, tbl.CustomerItemRef, " & _
            '    " tbl.CustomerItemRef2, " & _
            '    " tbl.CustomerItemDescr, tbl.VendorItemRef, tbl.ColorID, tbl.Color, tbl.OrderQty, tbl.Price, " & _
            '    " tbl.CustomerID, tbl.Customer, tbl.BuyerName, tbl.Department, tbl.VendorID, tbl.Vendor, tbl.VendorContact, " & _
            '    " tbl.TeamID, tbl.Team, tbl.TeamCoOrdinator, tbl.MRTeam, tbl.MR, tbl.LRID, tbl.LR, " & _
            '    " tbl.QRID, tbl.QR, tbl.QPAID, tbl.QPA, tbl.ShipModeDescr, tbl.ShipmentTerm, " & _
            '    " tbl.PortofLoading, tbl.PortofDischarge, tbl.FinalDestinaton, " & _
            '    " tbl.CurrDescr, tbl.PayTermDescr, tbl.PriceTermDescr, tbl.SeasonDescr, " & _
            '    " tbl.ShipToDescr, tbl.BillToDescr, " & _
            '    " tbl.ShippedTD, tbl.InspectedTD, tbl.AutoApprove " & _
            '    " From (" & strQry & ") tbl " & _
            '    " Where tbl.TeamMode > 0 And tbl.OrderQty > tbl.ShippedTD "
            'If CommonFxn.GetValidationValue(38) < 2 Then
            '    strQry &= "And tbl.InspectedTD > tbl.ShippedTD "
            'End If
            'strQry &= " Order By tbl.POID, tbl.POHdrRowID "
            ' --------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) Then Exit Function
            FillDetail = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Function
        Public Sub FillGrid()
            Dim intLoop, intI, intPOTypeID As Integer
            Dim strParam, strOneSet, strLastPOID, strPORef, strItemRef, strItemBody, strTooltip, strValue As String
            Dim blnCoordination, blnSales, blnPurchase As Boolean
            Dim dr() As DataRow

            If IsNothing(dtPODtl) Then Exit Sub

            strParam = "" : strLastPOID = ""

            Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<TR>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Select PO No.</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item Code</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item Description</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Order Quantity</TD>")
            If strVPOTypeID = "11" Or strVPOTypeID = "31" Or strVPOTypeID = "36" Then
                Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Accepted Qty</TD>")
                Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>" & IIf(strVendorID = "11", "Raw Material", "MRP No") & "</TD>")
                Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>" & IIf(strVendorID = "11", "Process", "Production Activity") & "</TD>")
                Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>" & IIf(strVendorID = "11", "Process Price", "Price") & "</TD>")
            Else
                Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item Price</TD>")
            End If

            Response.Write("</TR>")

            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For intLoop = intStartRow To dtPODtl.Rows.Count - 1
                If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For


                strParam = ""
                dr = dtPODtl.Select("VPOHdrID = '" & dtPODtl.Rows(intLoop).Item("VPOHdrID") & "' ")

                If strVPOTypeID = "11" Or strVPOTypeID = "31" Or strVPOTypeID = "36" Then
                    strParam = Trim(dtPODtl.Rows(intLoop).Item("VPOItemDtlID")) '0
                    strParam &= "~" & Trim(dtPODtl.Rows(intLoop).Item("VPOHdrID")) '1
                    strParam &= "~" & Trim(dtPODtl.Rows(intLoop).Item("ItemID")) '2
                    strParam &= "~" & Val(dtPODtl.Rows(intLoop).Item("OrderQty")) '3
                    strParam &= "~" & Val(dtPODtl.Rows(intLoop).Item("ItemPrice")) '4
                    strParam &= "~" & Val(dtPODtl.Rows(intLoop).Item("AcceptedQty")) '5
                    strParam &= "~" & Trim(dtPODtl.Rows(intLoop).Item("PR_RowID")) '6
                    strParam &= "~" & Trim(dtPODtl.Rows(intLoop).Item("ProcessID")) '7
                Else
                    strParam = Trim(dtPODtl.Rows(intLoop).Item("VPOItemDtlID")) '0
                    strParam &= "~" & Trim(dtPODtl.Rows(intLoop).Item("VPOHdrID")) '1
                    strParam &= "~" & Trim(dtPODtl.Rows(intLoop).Item("ItemID")) '2
                    strParam &= "~" & Val(dtPODtl.Rows(intLoop).Item("OrderQty")) '3
                    strParam &= "~" & Val(dtPODtl.Rows(intLoop).Item("ItemPrice")) '4
                    strParam &= "~" & Val(dtPODtl.Rows(intLoop).Item("AcceptedQty")) '5
                    strParam &= "~" '6
                    strParam &= "~" '7
                End If

                ' ------ Build PO Ref -----------------------
                strPORef = Trim(dtPODtl.Rows(intLoop).Item("IIVPONo"))
                ' -------------------------------------------

                Response.Write("<tr>")

                ' Buyer or Temporary PO No
                Response.Write("<td align=left valign=top  class='BorderRight BorderBottom'>")

                Response.Write("<a class='AncHomePage'  href='javascript:selectme(" & Chr(34) & strParam & Chr(34) & ")''>")
                Response.Write(strPORef & "</a>")

                Response.Write("&nbsp;</td>")

                ' Item Code
                Response.Write("<td class='BorderRight BorderBottom questext2' align='left' valign=top>" & Trim(dtPODtl.Rows(intLoop).Item("ItemNo")) & "&nbsp;</TD>")

                ' Item Description
                Response.Write("<td class='BorderRight BorderBottom questext2' align='left' valign=top>" & Trim(dtPODtl.Rows(intLoop).Item("ItemDescr")) & "&nbsp;</TD>")

                If strVPOTypeID = "11" Or strVPOTypeID = "31" Or strVPOTypeID = "36" Then
                    Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Val(dtPODtl.Rows(intLoop).Item("OrderQty")) & "&nbsp;</TD>")
                    Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Val(dtPODtl.Rows(intLoop).Item("AcceptedQty")) & "&nbsp;</TD>")
                    Response.Write("<td class='BorderRight BorderBottom questext2' align='left' valign=top>" & Trim(dtPODtl.Rows(intLoop).Item("RItemDescr")) & "&nbsp;</TD>")
                    Response.Write("<td class='BorderRight BorderBottom questext2' align='left' valign=top>" & Trim(dtPODtl.Rows(intLoop).Item("ProcessDescr")) & "&nbsp;</TD>")
                    Response.Write("<td class='BorderRight BorderBottom questext2' align='left' valign=top>" & Val(dtPODtl.Rows(intLoop).Item("ItemPrice")) & "&nbsp;</TD>")
                Else
                    ' Order Qty
                    Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Format(dtPODtl.Rows(intLoop).Item("OrderQty"), "##,##0.####") & "&nbsp;</TD>")
                    ' Item Price
                    Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Format(dtPODtl.Rows(intLoop).Item("ItemPrice"), "##,##0.####") & "&nbsp;</TD>")
                End If
                Response.Write("</TR>")
            Next
            Response.Write("<TR><TD colspan='10' class='silver BorderPageBottom'>&nbsp;</TD></TR>")

            Response.Write("</Table>")
        End Sub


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
            sbScript.Append(" InitJS('INVOICEVPOHELP', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
