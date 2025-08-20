
Imports C1.Web.UI.Controls.C1Menu
Imports System.Reflection
Namespace BuyerEaseBH

    Partial Class VPOInvoiceEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public DataSet, ds As DataSet
        Public dtHdr, dtItemDtl, dtPack, dtSize, dtFormType, dtTax, dtFormConfig, dtCommitNow, dt_TaxCalculation, dt_PORefNo, dt_challandtl As DataTable
        Public strOptionID, strpRowID, strVPOTypeID, strQry, strAuditLog, strCaptionConfigPrefix, strAnchorString, strPOIDs As String
        Public intDtFormat, intMode, intPOTypeID, intCloseMe, IsTabView, iStatus As Integer
        Public blnRefresh, blnShowPackDetails, IsPackingApplicable, IsPackingAgainstStock, blnPackingPending, _
            IsInvoiceCurrencyForex, IsShipTo, IsPOApprovalEnabled, IsPOCommodity, blnInvNoAutoGenerate As Boolean
        Public intExShowNoShow As BuyerEaseBH.FrontCommon.FormContentShow
        Public strTaxesCalculation As String = "TaxesCalculation"
#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub
        Protected WithEvents btnUpdate As System.Web.UI.HtmlControls.HtmlInputButton


        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

#Region " Form Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(VPOInvoiceEntry))

            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strVPOTypeID = Trim(Request("AssoType"))

            If Trim(Request("hdInvRowID")) <> "" Then strpRowID = Trim(Request("hdInvRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, Trim(strOptionID)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            blnInvNoAutoGenerate = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("72~69~69")) > 0    '0 = NonFeedable AND 1 = Feedable

            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CANCEL the Invoice " & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & "')")
            btnDelete.Attributes.Add("onclick", "return ConfirmInvDelete()")
            btnSubmit.Attributes.Add("onclick", "return jsCheckInvQty()")

            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the Invoice and Invoice item(s) ') ")
            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the work for Invoice and Invoice item(s) ') ")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the Invoice and Invoice item(s) ') ")
            btnApprove.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to APPROVE & LOCK the Invoice and Invoice item(s) ') ")

            Me.Title = "Invoice (No. " & Trim(dtHdr.Rows(0).Item("InvoiceNo")) & ") Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("VPOINVOICEENTRY")
            BuildDocMenu()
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
#End Region
#Region " Tab View Config "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Sub SaveTabConfig(ByVal strFormID As String, ByVal intNewSetting As Int16)
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveTabConfig(strFormID, intNewSetting)
        End Sub
#End Region

#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQuery As String = ""
            '
            ' ======== Load Header ===============================================================
            strQry = " Select ISNULL(InvHdr.pRowID, '') As pRowID, ISNULL(InvHdr.InvoiceNo,'') As InvoiceNo, ISNULL(InvHdr.VendorInvoiceNo,'') As VendorInvoiceNo, ISNULL(InvHdr.InvoiceDate,'') As InvoiceDate, ISNULL(InvHdr.OrderType, '') As OrderTypeID,  " & _
                     " (Case When InvHdr.OrderType = '01' Then 'Supplier Purchase Order' When InvHdr.OrderType = '11' Then 'Process Order' When InvHdr.OrderType = '31' Then 'Jobworker Order' When InvHdr.OrderType = '36' Then 'Internal JobWorker Order' When InvHdr.OrderType = '41' Then 'Vendor' End) As AssoTypeDescr, " & _
                     " ISNULL(InvHdr.VendorID,'') As VendorID, ISNULL(v.DisplayName,'') As VendorName, ISNULL(InvHdr.CompanyID,'') As CompanyID, ISNULL(InvHdr.TempInvoiceNo,'') As TempInvoiceNo, " & _
                     " ISNULL(Co.DisplayName,'') As CompanyName, ISNULL(InvHdr.Status, '') As Status, ISNULL(InvHdr.VPOID,'') As VPOID, ISNULL(InvHdr.TaxAmount,'') As TaxAmount, ISNULL(InvHdr.Remarks,'') As Remarks,Isnull(InvHdr.ProcessID,'') As ProcessID,Isnull(Activity.MainDescr,'') As PActivityDS  " & _
                     " From VPOInvoiceHdr InvHdr " & _
                     " Inner JOIN AssoHeader v on v.pRowID = InvHdr.VendorID " & _
                     " Left JOIN AssoHeader co on co.pRowID = InvHdr.CompanyID " & _
                     " Left Join GenMst Activity On Activity.pGenRowID = Isnull(InvHdr.ProcessID,'') And Activity.numVal3=(Case When InvHdr.OrderType in ('31','36') Then 3 Else 8 End) And Activity.GenID='045' " & _
                     " Where InvHdr.pRowID = '" & strpRowID & "'"

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            If dtHdr.Rows.Count < 1 Then Return False
            '------------------------------------------------------------------

            '----- Item Details -----------------------------------------------
            If strVPOTypeID <> "41" Then

                If strVPOTypeID = "01" Or strVPOTypeID = "11" Then
                    strQry = "Select Distinct ISNULL(InvPoDtl.pRowID, '') As pRowID, InvPoDtl.VPOItemDtlID, ISNULL(InvPoDtl.VPOHdrID, '') As VPOID, ISNULL(VPO.IIVPONo, '') As IIVPONo, ISNULL(MM.ItemNo, '') As ItemNo, " & _
                             " ISNULL(MM.ItemDescr, '') + (Case When ISNULL(Color.MainDescr,'') <> '' Then ' (' + ISNULL(Color.MainDescr,'') + ')' Else '' End) As ItemDescr, '' As ChallanRefNo,  " & _
                             " ISNULL(InvPoDtl.OrderQty,0) As OrderQty, ISNULL(InvPoDtl.InvoiceQty,0) As InvoiceQty, ISNULL(InvPoDtl.ItemPrice, 0) As ItemPrice, " & _
                             " ISNULL(InvPoDtl.InvoicePrice, 0) As InvoicePrice, ISNULL(InvPoDtl.TotalAmt,0) As TotalAmt, ISNULL(ItmDtl.Status, '') As VPOItemStatus,  " & _
                             " ISNULL(VPO.Status, '') As VPOStatus,Isnull(ReceivedQty,0) As ReceivedQty,Isnull(VPOItemProcessID,'') As VPOItemProcessID, " & IIf(strVPOTypeID = "01", " Isnull(ItmDtl.ShippedQty,0) As TotalShippedQty,", "") & " Sum(ISNULL(CPODtl.AcceptedQty,0)) As AcceptedQty_Old, 0 As RemoveFlag, " & _
                             " CHdr1.ChallanNo, InvPoDtl.ChallanHdrID, " & _
                             " ShippedQty = ISNULL((Select Sum(ISNULL(InvoiceQty,0)) From VPOInvoicePODtl Where VPOItemDtlID = InvPoDtl.VPOItemDtlID And ChallanHdrID = InvPoDtl.ChallanHdrID " & IIf(strVPOTypeID = "11", " And VPOItemProcessID = Isnull(InvPoDtl.VPOItemProcessID,'') ", "") & " ),Isnull(ItmDtl.ShippedQty,0)), " & _
                             " AcceptedQty = ISNULL((Select Sum(ISNULL(CPODtl.AcceptedQty,0)) " & _
                             "                      From ChallanPODtl CPODtl " & _
                             "                      Left Join ChallanDtl CDtl On CDtl.pRowID = CPODtl.ChallanDtlID " & _
                             "                      Left Join ChallanHdr CHdr1 On CHdr1.pRowID = CDtl.ChallanHdrID " & _
                             "                      Where CDtl.ChallanHdrID = InvPoDtl.ChallanHdrID And CHdr1.Status='70' And CPODtl.VPOItemDtlID = InvPoDtl.VPOItemDtlID) ,SUM(ISNULL(CPODtl.AcceptedQty,0))) " & _
                             " From VPOInvoicePODtl InvPoDtl " & _
                             " Inner Join VPOHdr VPO On VPO.pRowID = InvPoDtl.VPOHdrID " & _
                             " Inner Join VPOItemDtl ItmDtl On ItmDtl.pRowID = InvPoDtl.VPOItemDtlID " & _
                             " Left Join vwMaterialMst MM On MM.pRowID = InvPoDtl.ItemID " & _
                             " Left Join ChallanPODtl CPODtl On CPODtl.VPOItemDtlID = ItmDtl.pRowID " & _
                             " Left Join ChallanDtl CDtl On CDtl.pRowID = CPODtl.ChallanDtlID " & _
                             " Left Join ChallanHdr CHdr On CHdr.pRowID = CDtl.ChallanHdrID " & _
                             " Left Join ChallanHdr CHdr1 On CHdr1.pRowID = InvPoDtl.ChallanHdrID " & _
                             " Left Join GenMst Color On Color.pGenRowID = ItmDtl.ColorID And Color.GenID='010' " & _
                             " Where InvPoDtl.InvoiceHdrID = '" & Trim(strpRowID) & "' And CHdr.Status='70' " & _
                             " Group By InvPoDtl.pRowID,InvPoDtl.VPOItemDtlID,ISNULL(InvPoDtl.VPOHdrID, ''),ISNULL(VPO.IIVPONo, ''), ISNULL(MM.ItemNo, ''),ISNULL(MM.ItemDescr, '') + (Case When ISNULL(Color.MainDescr,'') <> '' Then ' (' + ISNULL(Color.MainDescr,'') + ')' Else '' End), ISNULL(InvPoDtl.OrderQty,0),ISNULL(InvPoDtl.InvoiceQty,0),ISNULL(InvPoDtl.ItemPrice,0),ISNULL(InvPoDtl.InvoicePrice,0), ISNULL(InvPoDtl.TotalAmt,0),ISNULL(ItmDtl.Status, ''),ISNULL(VPO.Status, ''),Isnull(ItmDtl.ShippedQty,0),Isnull(ReceivedQty,0),Isnull(VPOItemProcessID,''),CHdr1.ChallanNo, InvPoDtl.ChallanHdrID "

                    If strVPOTypeID = "11" Then
                        strQry = "Select INV.*,Isnull(RMat.ItemDescr,'') + (Case When ISNULL(Color.MainDescr,'') <> '' Then ' (' + ISNULL(Color.MainDescr,'') + ')' Else '' End) As RMatDescr,Isnull(RMat.ItemNo,'') As RMatNo,Isnull(PR.ShippedQty,0) As TotalShippedQty, (case When Isnull(INV.ShippedQty,0) = 0 Then Isnull(PR.ShippedQty,0) Else Isnull(INV.ShippedQty,0) End) As PShippedQty  from ( " & strQry & " ) As INV "
                        strQry &= "Inner Join VPOItemProcess PR on PR.pRowID=Isnull(VPOItemProcessID,'') "
                        strQry &= "Inner Join VPORawMaterial RM on RM.pRowID=Isnull(VPORawMatID,'')  "
                        strQry &= "Left Join vwMaterialMst RMat On RMat.pRowID = RM.RMaterialID "
                        strQry &= "Left Join GenMst Color On Color.pGenRowID=Isnull(RM.ColorID,'') And Color.GenID='010' "
                    Else
                        strQry &= " Order By InvPoDtl.VPOItemDtlID, ISNULL(InvPoDtl.pRowID,'') "
                    End If

                Else
                    strQry = "Select Distinct " & _
                      " InvPoDtl.pRowID,InvPoDtl.VPOItemDtlID,ISNULL(InvPoDtl.VPOHdrID, '') As VPOID,ISNULL(VPO.IIVPONo, '') As IIVPONo,ISNULL(MM.ItemNo, '') As ItemNo," & _
                      " ISNULL(MM.ItemDescr, '') As ItemDescr,Isnull(CS.POMRPHdrID,'') As RMatDescr,ISNULL(InvPoDtl.OrderQty,0) As OrderQty, ISNULL(InvPoDtl.InvoiceQty,0) As InvoiceQty,  " & _
                      " ISNULL(InvPoDtl.ItemPrice, 0) As ItemPrice,ISNULL(InvPoDtl.InvoicePrice, 0) As InvoicePrice,ISNULL(InvPoDtl.TotalAmt,0) As TotalAmt,Isnull(VOut.ShippedQty,0) As TotalShippedQty,Isnull(ReceivedQty,0) As ReceivedQty, " & _
                      " Sum(Isnull(CPDTL.AcceptedQty,0)) As AcceptedQty_Old, 0 As RemoveFlag,Isnull(VPOItemProcessID,'') As VPOItemProcessID,'' As ChallanRefNo/*, CHdr.pRowID As ChallanHdrID*/, " & _
                      " CHdr1.ChallanNo, InvPoDtl.ChallanHdrID, "
                    ' Shipped Qty should be calculated Challan wise, On 07 jan 2015 On request of toram - Mohit
                    ' ISNULL part of ShippedQty picks old Shipped Qty because already generated invoices should display correct values ( for Toram)
                    strQry &= " ShippedQty = ISNULL((Select Sum(ISNULL(InvoiceQty,0)) From VPOInvoicePODtl Where VPOItemDtlID = InvPoDtl.VPOItemDtlID And ChallanHdrID = InvPoDtl.ChallanHdrID And VPOItemProcessID = Isnull(InvPoDtl.VPOItemProcessID,'') ),Isnull(VOut.ShippedQty,0)), "
                    strQry &= " AcceptedQty = ISNULL((Select Sum(ISNULL(CPODtl.AcceptedQty,0)) " & _
                        "                           From ChallanPODtl CPODtl " & _
                        "                           Left Join ChallanDtl CDtl On CDtl.pRowID = CPODtl.ChallanDtlID " & _
                        "                           Left Join Challanhdr CHdr1 on CHdr1.pRowID=CDtl.ChallanhdrID  " & _
                        "                           Where CDtl.ChallanHdrID = InvPoDtl.ChallanHdrID And CHdr1.Status='70' And Isnull(CPODtl.VPOInputItemDtlID,'') = Isnull(InvPoDtl.VPOItemProcessID,'')) ,SUM(ISNULL(CPDTL.AcceptedQty,0))) "
                    strQry &= " From VPOInvoicePODtl InvPoDtl  " & _
                      " Left Join ItemMst MM On MM.pRowID = InvPoDtl.ItemID  " & _
                      " Inner Join VPOHdr VPO On VPO.pRowID = InvPoDtl.VPOHdrID " & _
                      " Inner Join VPOMRPRef Ref On Ref.pRowID = InvPoDtl.VPOItemDtlID " & _
                      " Left Join POMRPCostSheet CS on CS.pRowID=Ref.MRPCostSheetID " & _
                      " Inner Join VPOOutputMaterialDtl VOut on Isnull(VOut.pRowID,'')=Isnull(InvPoDtl.VPOItemProcessID,'')  " & _
                      " Left Join ChallanPODtl CPDTL on Isnull(CPDTL.VPOInputItemDtlID,'')=VOut.pRowID " & _
                      " Left Join  ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                      " Left Join Challanhdr CHdr on CHdr.pRowID=CDtl.ChallanhdrID  " & _
                      " Left Join ChallanHdr CHdr1 On CHdr1.pRowID = InvPoDtl.ChallanHdrID " & _
                      " Where InvPoDtl.InvoiceHdrID = '" & Trim(strpRowID) & "' And CHdr.Status='70'  " & IIf(Trim(strVPOTypeID) = "31", " And CHdr.TrxType in ('14')", "") & "" & _
                      " Group By InvPoDtl.pRowID,InvPoDtl.VPOItemDtlID,ISNULL(InvPoDtl.VPOHdrID, ''),ISNULL(VPO.IIVPONo, ''),ISNULL(MM.ItemNo, ''),ISNULL(MM.ItemDescr, '')," & _
                      " Isnull(CS.POMRPHdrID,''),ISNULL(InvPoDtl.OrderQty,0), ISNULL(InvPoDtl.InvoiceQty,0), ISNULL(InvPoDtl.ItemPrice, 0),ISNULL(InvPoDtl.InvoicePrice, 0)," & _
                      " ISNULL(InvPoDtl.TotalAmt,0),Isnull(VOut.ShippedQty,0),Isnull(ReceivedQty,0),Isnull(VPOItemProcessID,'')/*,CHdr.pRowID,ISNULL(CHdr.ChallanNo,'')*/,CHdr1.ChallanNo, InvPoDtl.ChallanHdrID  "
                End If


                strQry &= "          " & Chr(253) & "            "



                If Trim(dtHdr.Rows(0).Item("OrderTypeID")) = "01" Or Trim(dtHdr.Rows(0).Item("OrderTypeID")) = "11" Then

                    strQry &= " Select Distinct POHdr.pRowID,POHdr.IIPONo,POHdr.BuyerPONo,ISNULL(Ref.VPOItemDtlID, '') As VPO_DtlID   "
                    strQry &= " from VPOMRPRef Ref  "
                    strQry &= " Inner Join POMRPCostSheet CS on CS.pRowID=Ref.MRPCostSheetID "
                    strQry &= " Inner Join POMRPHdr MRP on MRP.pRowID=CS.POMRpHdrID "
                    strQry &= " Inner Join POItemDtl PDTL on PDTL.pRowID=MRP.POItemDtlID "
                    strQry &= " Inner Join POItemHdr PHdr on PHdr.pRowID=PDTL.POItemHdrID "
                    strQry &= " Inner Join POHdr POHdr on POHdr.pRowID=PHdr.POID "
                    strQry &= " Where Ref.recEnable=1 And CS.recEnable=1  "
                    strQry &= " And Ref.VPOItemDtlID In ( "
                    strQry &= " Select VPOItemDtlID from VPOInvoicePODtl Where recEnable=1 And InvoiceHdrID='" & Trim(strpRowID) & "' "
                    strQry &= " )"
                Else
                    strQry &= " Select Distinct POHdr.pRowID,POHdr.IIPONo,POHdr.BuyerPONo,ISNULL(Ref.pRowID, '') As VPO_DtlID  from  VPOMRPRef Ref "
                    strQry &= " Inner Join VPOOutputMaterialDtl VDTL on VDTL.VPOMRPRefID=Ref.pRowID "
                    strQry &= " Inner Join POMRPCostSheet CS on CS.pRowID=Ref.MRPCostSheetID "
                    strQry &= " Inner Join POMRPHdr MRP on MRP.pRowID=CS.POMRpHdrID   "
                    strQry &= " Inner Join POItemDtl PDTL on PDTL.pRowID=MRP.POItemDtlID  "
                    strQry &= " Inner Join POItemHdr PHdr on PHdr.pRowID=PDTL.POItemHdrID   "
                    strQry &= " Inner Join POHdr POHdr on POHdr.pRowID=PHdr.POID   "
                    strQry &= " Where VDTL.recEnable=1 And CS.recEnable=1 And ISNULL(Ref.pRowID, '') in  "
                    strQry &= " (Select VPOItemDtlID from VPOInvoicePODtl Where recEnable=1 And InvoiceHdrID='" & Trim(strpRowID) & "' )  "
                End If
                strQry &= "          " & Chr(253) & "            "
                strQry &= "Select CHDR.pRowID,CHDR.ChallanNo, CHdr.ChallanNo As ChallanRefNo,Isnull(CPDTL.VpoItemDtlId,'') As VPOItemDtlID,Isnull(CPDTL.VPOInputItemDtlID,'') As VPOInputItemDtlID,ISNULL(CPDTL.AcceptedQty,0) As AcceptedQty from ChallanPODtl CPDTL "
                strQry &= "Inner Join ChallanDTL CDTL on CDTL.prowID=CPDTL.ChallanDTLID "
                strQry &= "Inner Join ChallanHDR CHDR on CHDR.prowID=CDTL.ChallanHDRID "
                strQry &= "Where TrxType in('11','13','14') And CHDR.Status='70' "
                If strVPOTypeID = "01" Or strVPOTypeID = "11" Then
                    strQry &= " And CHDR.Numval1=0 And Isnull(CPDTL.VpoItemDtlId,'') In "
                    strQry &= "(Select VPOItemDtlID from VPOInvoicePODtl Where recEnable=1 And InvoiceHdrID='" & Trim(strpRowID) & "' ) "
                Else
                    strQry &= " /*And CHDR.Numval1=0*/ And Isnull(CPDTL.VPOInputItemDtlID,'') In "
                    strQry &= "(Select Isnull(VPOItemProcessID,'') from VPOInvoicePODtl Where recEnable=1 And InvoiceHdrID='" & Trim(strpRowID) & "' ) "
                End If
               

            Else
                strQry = "Select ISNULL(InvPoDtl.pRowID, '') As pRowID, ISNULL(InvPoDtl.VPOHdrID, '') As VPOID, ISNULL(CHdr.ChallanNo, '') As IIVPONo, ISNULL(IM.ItemNo, '') As ItemNo," & _
                        " ISNULL(IM.ItemDescr, '') As ItemDescr, ISNULL(CDtl.AcceptedQty,0) As AcceptedQty, ISNULL(CHdr.ChallanRefNo, '') As ChallanRefNo,   ISNULL(CDtl.AcceptedQty, '') As OrderQty," & _
                        " ISNULL(InvPoDtl.InvoiceQty, '') As InvoiceQty, ISNULL(InvPoDtl.ItemPrice, '') As ItemPrice,  ISNULL(InvPoDtl.InvoicePrice, '') As InvoicePrice, ISNULL(InvPoDtl.TotalAmt, '') As TotalAmt, " & _
                        " ISNULL(CHdr.Status, '') As VPOStatus, 0 As RemoveFlag,Isnull(ReceivedQty,0) As  ReceivedQty " & _
                        " From VPOInvoicePODtl InvPoDtl " & _
                        " Inner Join ChallanHdr CHdr On CHdr.pRowID = InvPoDtl.VPOHdrID  " & _
                        " Left Join ChallanPODtl CDtl On CDtl.pRowID = InvPoDtl.VPOItemDtlID  " & _
                        " Left Join ItemMst IM On IM.pRowID = InvPoDtl.ItemID " & _
                        " Where InvPoDtl.InvoiceHdrID = '" & Trim(strpRowID) & "' " & _
                        " Order By ISNULL(InvPoDtl.pRowID,'') "
            End If



            DataSet = CommonFxn.GetData(strQry)
            dtItemDtl = DataSet.Tables(0)
            If strVPOTypeID <> "41" Then
                dt_PORefNo = DataSet.Tables(1)
                dt_challandtl = DataSet.Tables(2)
            End If
            ' ====================================================================================
            LoadTaxCalculationData(strpRowID)

            ' ---- Set Mode ----------------------------------------------------
            CheckMode()
            '-----------------------------------------
            Return True
        End Function
        Private Function LoadTaxCalculationData(ByVal pRowID As String) As Boolean
            Dim strSql As String
            Dim DS As DataSet
            strSql = "  Select VTax.pRowID As Row_ID, Isnull(VTax.InvoiceHdrID,'') As InvoiceHdrID, VTax.TaxHeadID, Isnull(MainDescr,'') As TaxHeadName, "
            strSql &= " Isnull(VTax.SeqNo,0) As SeqNo, Isnull(VTax.TaxFormulaType,0) As TaxFormulaType, "
            strSql &= " Isnull(VTax.TaxFormulaValue,0) As TaxFormulaValue, Isnull(TaxCalculateValue,0) As TaxCalculateValue, VTax.recEnable, VTax.recDirty from VPOInvoiceTaxDtl VTax "
            strSql &= " Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID   "
            strSql &= " Where "
            strSql &= " Gen.GenID='115' And VTax.recEnable=1 "
            strSql &= " And Isnull(VTax.InvoiceHdrID,'')='" & pRowID & "' "
            DS = CommonFxn.GetData(strSql)
            If IsNothing(DS) Then Return False
            dt_TaxCalculation = DS.Tables(0)
            Return True
        End Function
        Private Sub BuildDocMenu()
            mnuDocPrint.DisplayVisible = Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1
            If Not mnuDocPrint.DisplayVisible Then Exit Sub

            ' --- Clear Menu --------------------------------
            mnuDocPrint.Items.Clear()
            ' -----------------------------------------------
            Dim c1MenuItem As New C1MenuItem
            ' -----------------------------------------------
            ' -----Submit------------------------------------
            If btnSubmit.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:callSubmit(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")", "..\sysImages\icon_Save.gif")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------
            ' --- Hold PO --------------------------------------
            If btnHold.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Hold", "javascript:ClickServerSizeButton(" & Chr(34) & btnHold.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(20))
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' --- Close PO -------------------------------------
            If btnClose.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(65))
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' --- Cancel PO ------------------------------------
            If btnCancel.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Cancel", "javascript:ClickServerSizeButton(" & Chr(34) & btnCancel.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(50))
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' --- Delete PO ------------------------------------
            If btnDelete.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.CrossRed))
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' --- Rework PO ------------------------------------
            If btnRework.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.UndoIcon))
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' --- Approve PO -----------------------------------
            If btnApprove.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Approve", "javascript:ClickServerSizeButton(" & Chr(34) & btnApprove.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(70, , True))
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------

            ' === Print Sub Menu ================================================================
            c1MenuItem = FrontObject.CreateC1MenuItem(0, " Print", "javascript:PrintDocs('VPOINVOICEPRINT','" & Trim(strpRowID) & "','VPOINVOICEPRINT',1)", "..\sysImages\Print.jpg")
            mnuDocPrint.Items.Add(c1MenuItem)

            ' Added by Amit Tiwari On 20-Nov-2014 For link of Print MRP

            mnuDocPrint.ClickToOpen = CBool(CommonFxn.User.ScreenType)

        End Sub
        Private Sub CheckMode()
            FrontObject = New FrontCommon(CommonFxn)
            Dim blnEdit, blnApprove, blnDelete, blnHold, blnClose As Boolean

            ' --------------------------------------------------------------------------------
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") 'Edit
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnHold = blnApprove : If Not blnHold Then blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
            blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            ' --------------------------------------------------------------------------------

            '' Status : 00_Open_65_Close_50_Cancel_20_Hold_70_Approve
            btnSubmit.Visible = blnEdit And Val(dtHdr.Rows(0).Item("Status")) < 20
            btnDelete.Visible = blnDelete And Val(dtHdr.Rows(0).Item("Status")) < 40 ''Delete
            btnCancel.Visible = blnApprove And (Val(dtHdr.Rows(0).Item("Status")) < 40) ''Cancel
            btnClose.Visible = blnApprove And (Val(dtHdr.Rows(0).Item("Status")) < 40 Or Val(dtHdr.Rows(0).Item("Status")) >= 70) And (blnClose) ''Close
            btnHold.Visible = blnHold And (Val(dtHdr.Rows(0).Item("Status")) < 20) 'Hold
            btnApprove.Visible = blnApprove And Val(dtHdr.Rows(0).Item("Status")) <= 20 ''Approve
            btnRework.Visible = (blnHold And Val(dtHdr.Rows(0).Item("Status")) = 20) Or (blnApprove And Val(dtHdr.Rows(0).Item("Status")) > 20)
            ' -------------------------------------------------------------------------------------------------------


        End Sub
#End Region

#Region " Display Item Details "
        Public Sub DisplayItemDetails()
            If dtHdr.Rows(0).Item("pRowID") = "" Or IsNothing(dtItemDtl) Then Exit Sub
            Dim dr_chl As DataRow()
            Dim j, intTotalMRApprovalApplicable, intCount As Integer
            Dim blnApprove, blnIsPODelayed, blnItemChange As Boolean
            Dim strValue, strPORef, strBuyerPONo, strPOID, strItemID, strVPOItemProcessID As String
            Dim ActualAcceptedQty, InvoiceQty, ShippedQty, AcceptedQty As Decimal
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            ActualAcceptedQty = 0 : InvoiceQty = 0 : ShippedQty = 0 : AcceptedQty = 0
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "VPOItemDetails")
            ' == Put Table Title ======================================================================================
            Response.Write("<table name='exHdrItemDetails' id='exHdrItemDetails'  " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='20'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ItemDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgItemDetails' id='exImgItemDetails' />")
            Response.Write("&nbsp;<a id='ItemDetails' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPOItemDetails" & Chr(34) & ")'>")
            Response.Write("Item Details")
            If dtItemDtl.Rows.Count > 0 Then Response.Write(" [" & Format(dtItemDtl.Rows.Count, "##,##0") & "]")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap width='96%' colspan='1' align='left' valign='middle' class='BorderTopSilver Bold SmallCap'></td>")
            Response.Write("<td id='exItemDetails' name='exItemDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightWhite questions'>")
            'If intMode <> 0 Then

            'End If
            Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:callSubmit(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ",0)'/>")
            'If intMode <> 0 Then
            Response.Write("<input id='btnAddDtl' name='btnAddDtl' class='InputTopButton AncHomePage XXSmall' type='button' value='Add' onclick='javascript:OpenDtlHelp()' style='40px; height: 20px' />")
            'End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "VPOItemDetails" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            Response.Write("<tr id='exItemDetails' name='exItemDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderTopWhite BorderRightSilver'>")
            Response.Write("<input id='hdmaxRow' style='display:none' name='hdmaxRow' value='" & dtItemDtl.Rows.Count & "' />")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' id='Tbl_Inv' name='Tbl_Inv'>")
            ' -- Column Heading ---------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Sr. No.</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Purchase Order No.</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Customer PO No.</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Item No.</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Item Description</td>")
            If strVPOTypeID = "11" Then Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Raw Material</td>")
            If strVPOTypeID = "31" Or strVPOTypeID = "36" Then Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>MRP No</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Total <br/>Accepted Qty</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Previously <br/>Shipped Qty</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Accepted <br/> Qty</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Total <br/>Shipped Qty</td>")

            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Balance <br/>To Ship</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Challan Ref.</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Accepted Qty</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Invoice Qty</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>PO Item Price</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Invoice Price</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Amount</td>")

            Response.Write("<td valign=middle align=center class='silver Bold XXSmall'>Remove</td>")
            Response.Write("</tr>")

            ' -- Details ----------------------------------------------------------
            intTotalMRApprovalApplicable = 0 : strBuyerPONo = "" : blnIsPODelayed = False : strPOID = "" : strItemID = "" : blnItemChange = True : intCount = 0
            strVPOItemProcessID = ""
            For j = 0 To dtItemDtl.Rows.Count - 1
                ' ------ Build PO Ref -----------------------
                strPORef = Trim(dtItemDtl.Rows(j).Item("IIVPONo"))
                ' -------------------------------------------
                If Trim(dtItemDtl.Rows(j).Item("VPOID")) <> strPOID OrElse Trim(dtItemDtl.Rows(j).Item("VPOItemDtlID")) <> strItemID OrElse Trim(dtItemDtl.Rows(j).Item("VPOItemProcessID")) <> strVPOItemProcessID Then
                    blnItemChange = True
                    intCount += 1
                Else
                    blnItemChange = False
                End If
                If strVPOTypeID = "01" Or strVPOTypeID = "11" Or strVPOTypeID = "31" Or strVPOTypeID = "36" Then
                    ActualAcceptedQty = Val(dtItemDtl.Rows(j).Item("AcceptedQty"))

                    If strVPOTypeID = "11" Then
                        ShippedQty = Val(dtItemDtl.Rows(j).Item("PShippedQty"))
                    Else
                        ShippedQty = Val(dtItemDtl.Rows(j).Item("ShippedQty"))
                    End If
                    InvoiceQty = Val(dtItemDtl.Rows(j).Item("InvoiceQty"))
                    If InvoiceQty > 0 And ShippedQty > 0 Then
                        AcceptedQty = ActualAcceptedQty - (ShippedQty - InvoiceQty)
                    Else
                        AcceptedQty = ActualAcceptedQty
                    End If
                    If AcceptedQty < 0 Then AcceptedQty = 0
                Else
                    AcceptedQty = Val(dtItemDtl.Rows(j).Item("ReceivedQty"))
                End If
                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight " & IIf(blnItemChange, "BorderTop", "") & " yellow'>")
                'Response.Write("&nbsp;" & (j + 1) & ".&nbsp;")
                If blnItemChange Then Response.Write("&nbsp;" & (intCount) & ".&nbsp;")
                Response.Write("<input id='hdpRowID_" & j & "' name='hdpRowID_" & j & "' type='hidden' value='" & Trim(dtItemDtl.Rows(j).Item("pRowID")) & "' />")
                'Response.Write("<input id='hdPOItemStatus' name='hdPOItemStatus' type='hidden' value='" & dtItemDtl.Rows(j).Item("VPOItemStatus") & "' />")
                Response.Write("<input id='hdInvItemDescr' name='hdInvItemDescr' type='hidden' value='" & Replace(Trim(dtItemDtl.Rows(j).Item("ItemDescr")), "'", "&#39;") & "' />")
                Response.Write("<input type='hidden' id='hdChallanRefNo_" & j & "' name='hdChallanRefNo_" & j & "' value='" & Replace(Trim(dtItemDtl.Rows(j).Item("ChallanRefNo")), "'", "&#39;") & "' />")
                Response.Write("<input type='hidden' id='hdAcceptedQty_" & j & "' name='hdAcceptedQty_" & j & "' value='" & Format(AcceptedQty, "##0.####") & "' />")
                Response.Write("<input type='hidden' id='hdInvoiceQty_" & j & "' name='hdInvoiceQty_" & j & "' value='" & Format(dtItemDtl.Rows(j).Item("OrderQty"), "##0.####") & "' />")
                Response.Write("<input type='hidden' id='hdItemPrice_" & j & "' name='hdItemPrice_" & j & "' value='" & Format(dtItemDtl.Rows(j).Item("ItemPrice"), "##0.####") & "' />")
                Response.Write("<input type='hidden' id='hdInvoicePrice_" & j & "' name='hdInvoicePrice_" & j & "' value='" & Format(dtItemDtl.Rows(j).Item("InvoicePrice"), "##0.####") & "' />")
                Response.Write("<input type='hidden' id='hdTotalAmt_" & j & "' name='hdTotalAmt_" & j & "' value='" & Format(dtItemDtl.Rows(j).Item("TotalAmt"), "##0.####") & "' />")

                Response.Write("&nbsp;</td>")

                ' VPO No.
                Response.Write("<td align='left' valign='top' nowrap class='BorderRight " & IIf(blnItemChange, "BorderTop", "") & " yellow' >")
                'strValue = IIf(Val(dtItemDtl.Rows(j).Item("VPOStatus")) = 20 Or Val(dtItemDtl.Rows(j).Item("VPOStatus")) = 50 Or (IsPOApprovalEnabled And Val(dtItemDtl.Rows(j).Item("VPOStatus")) = 0), "ErrorMessage", "questions")
                If blnItemChange Then
                    Response.Write("<a id='ancPONo_" & j & "' href=javascript:jsCallMasterForm(" & Chr(34) & "VPO_ENT" & Chr(34) & ",302041000," & Chr(34) & dtHdr.Rows(0).Item("OrderTypeID") & Chr(34) & "," & Chr(34) & "2" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & dtItemDtl.Rows(j).Item("VPOID") & Chr(34) & ") class='" & strValue & "'>")
                    Response.Write(strPORef)
                    Response.Write("</a>&nbsp;")
                End If
                Response.Write("</td>")

                If strVPOTypeID <> "41" Then
                    Dim dRow_Output As DataRow()
                    Dim sBuyerPONo, strBuyerPOString As String

                    dRow_Output = dt_PORefNo.Select(" VPO_DtlID='" & dtItemDtl.Rows(j).Item("VPOItemDtlID") & "' ")
                    sBuyerPONo = "" : strBuyerPOString = ""
                    For D = 0 To dRow_Output.Length - 1
                        'If sBuyerPONo = Trim(dRow_Output(D)("BuyerPONo")) Then
                        sBuyerPONo = Trim(dRow_Output(D)("BuyerPONo"))
                        'End If
                        If InStr(strBuyerPOString, sBuyerPONo) < 1 Then strBuyerPOString &= IIf(Trim(strBuyerPOString) = "", "", ", ") & sBuyerPONo
                    Next
                    ' Customer PO No.
                    Response.Write("<td align='left' valign='top' class='" & IIf(blnItemChange, "BorderTop", "") & " BorderRight yellow'>")
                    'strValue = IIf(Val(dtItemDtl.Rows(j).Item("VPOItemStatus")) = 20 Or Val(dtItemDtl.Rows(j).Item("VPOItemStatus")) = 50, "ErrorMessage", "questions")
                    If blnItemChange Then
                        Response.Write("<a id='ancCustRef_" & j & "' href=javascript:CallForm('POI','" & dtItemDtl.Rows(j).Item("VPOID") & "','" & dtItemDtl.Rows(j).Item("pRowID") & "') class='" & strValue & "'></a>")
                        Response.Write(strBuyerPOString)
                    End If
                    Response.Write("&nbsp;</td>")
                Else
                    ' Customer PO No.
                    Response.Write("<td align='left' valign='top' class='" & IIf(blnItemChange, "BorderTop", "") & " BorderRight yellow'>")
                    'strValue = IIf(Val(dtItemDtl.Rows(j).Item("VPOItemStatus")) = 20 Or Val(dtItemDtl.Rows(j).Item("VPOItemStatus")) = 50, "ErrorMessage", "questions")
                    'Response.Write("<a id='ancCustRef_" & j & "' href=javascript:CallForm('POI','" & dtItemDtl.Rows(j).Item("VPOID") & "','" & dtItemDtl.Rows(j).Item("pRowID") & "') class='" & sBuyerPONo & "'></a>")
                    Response.Write("&nbsp;</td>")
                End If


                ' Item No.
                Response.Write("<td align='left' valign='top' nowrap class='BorderRight " & IIf(blnItemChange, "BorderTop", "") & " yellow'>")
                If blnItemChange Then Response.Write("<label id='lblItemNo' name='lblItemNo' type='text' class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;'>" & Trim(dtItemDtl.Rows(j).Item("ItemNo")) & "</label>")
                Response.Write("</td>")

                ' Item Descr.
                Response.Write("<td align='left' valign='top' nowrap class='BorderRight " & IIf(blnItemChange, "BorderTop", "") & " yellow'>")
                If blnItemChange Then Response.Write("<label id='lblItemDescr' name='lblItemDescr' type='text' class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;'>" & Trim(dtItemDtl.Rows(j).Item("ItemDescr")) & "</label>")
                Response.Write("</td>")
                If strVPOTypeID = "11" Or strVPOTypeID = "31" Or strVPOTypeID = "36" Then
                    Response.Write("<td align='left' valign='top' nowrap class='BorderRight " & IIf(blnItemChange, "BorderTop", "") & " yellow'>")
                    If blnItemChange Then Response.Write("<label id='lblItemDescr' name='lblItemDescr' type='text' class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;'>" & Trim(dtItemDtl.Rows(j).Item("RMatDescr")) & "</label>")
                    Response.Write("</td>")
                End If

                ' Total Accepted Qty
                Response.Write("<td align='center' valign='top' nowrap class='BorderRight " & IIf(blnItemChange, "BorderTop", "") & " yellow'>")
                If blnItemChange Then Response.Write("<label id='lblItemDescr' name='lblItemDescr' type='text' class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;'>" & dtItemDtl.Rows(j).Item("AcceptedQty_Old") & "</label>")
                Response.Write("</td>")

                Dim InvQty As Double
                InvQty = FrontObject.ComputeDataTable(dtItemDtl, "SUM(InvoiceQty)", "VPOItemDtlID = '" & dtItemDtl.Rows(j).Item("VPOItemDtlID") & "'" & IIf(InStr("_11_31_36_", strVPOTypeID), " And VPOItemProcessID='" & dtItemDtl.Rows(j).Item("VPOItemProcessID") & "'", ""))

                ' Previously Shipped Qty
                Response.Write("<td align='center' title='Total Quantity Shipped other than this invoice' valign='top' nowrap class='BorderRight " & IIf(blnItemChange, "BorderTop", "") & " yellow'>")
                If blnItemChange Then Response.Write("<label id='lblPShippedQty' name='lblPShippedQty' type='text' class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;'>" & Math.Round(dtItemDtl.Rows(j).Item("TotalShippedQty") - InvQty, 2) & "</label>")
                Response.Write("</td>")

                ' Accepted Qty
                Response.Write("<td align='center' valign='top' nowrap class='BorderRight " & IIf(blnItemChange, "BorderTop", "") & " yellow'>")
                If blnItemChange Then Response.Write("<label id='lblAcceptedQty' name='lblAcceptedQty' type='text' class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;'>" & Math.Round(dtItemDtl.Rows(j).Item("AcceptedQty_Old") - (dtItemDtl.Rows(j).Item("TotalShippedQty") - InvQty), 2) & "</label>")
                Response.Write("</td>")

                ' Total Shipped Qty
                Response.Write("<td align='center' title='Total Shipped Qty including this invoice' valign='top' nowrap class='BorderRight " & IIf(blnItemChange, "BorderTop", "") & " yellow'>")
                If blnItemChange Then Response.Write("<label id='lblTShippedQty' name='lblTShippedQty' type='text' class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;'>" & Math.Round(dtItemDtl.Rows(j).Item("TotalShippedQty"), 2) & "</label>")
                Response.Write("</td>")


                ' Balance To Ship
                Response.Write("<td align='center' valign='top' nowrap class='BorderRight " & IIf(blnItemChange, "BorderTop", "") & " yellow'>")
                If blnItemChange Then Response.Write("<label id='lblBalToShip' name='lblBalToShip' type='text' class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;'>" & Math.Round(dtItemDtl.Rows(j).Item("AcceptedQty_Old") - dtItemDtl.Rows(j).Item("TotalShippedQty"), 2) & "</label>")
                Response.Write("</td>")

                ' Challan Ref
                Response.Write("<td align='center' valign='top' nowrap class='BorderRight BorderTop  yellow'>")
                If strVPOTypeID = "01" Or strVPOTypeID = "11" Then
                    If Not IsDBNull(dtItemDtl.Rows(j).Item("ChallanHdrID")) Then
                        Response.Write("<a href=javascript:jsCallMasterForm('STOCKTRANX','" & Trim(dtItemDtl.Rows(j).Item("ChallanHdrID")) & "','302022000','" & IIf(strVPOTypeID = "01", "11", "13") & "') >" & dtItemDtl.Rows(j).Item("ChallanNo") & "</a>")
                    Else
                        dr_chl = dt_challandtl.Select("VPOItemDtlID='" & Trim(dtItemDtl.Rows(j).Item("VPOItemDtlID")) & "'")
                        If dr_chl.Length > 0 Then
                            For C = 0 To dr_chl.Length - 1
                                If C > 0 Then Response.Write("<br>")
                                Response.Write("<a href=javascript:jsCallMasterForm('STOCKTRANX','" & Trim(dr_chl(C).Item("pRowID")) & "','302022000','" & IIf(strVPOTypeID = "01", "11", "13") & "') >" & IIf(Trim(dr_chl(C).Item("ChallanRefNo")) <> "", Trim(dr_chl(C).Item("ChallanRefNo")), Trim(dr_chl(C).Item("ChallanNo"))) & "</a>")
                            Next
                        End If
                    End If

                ElseIf strVPOTypeID = "31" Or strVPOTypeID = "36" Then
                    If Not IsDBNull(dtItemDtl.Rows(j).Item("ChallanHdrID")) Then
                        Response.Write("<a href=javascript:jsCallMasterForm('STOCKTRANX','" & Trim(dtItemDtl.Rows(j).Item("ChallanHdrID")) & "','302021000','" & IIf(strVPOTypeID = "31", "14", "31") & "') >" & dtItemDtl.Rows(j).Item("ChallanNo") & "</a>")
                    Else
                        dr_chl = dt_challandtl.Select("VPOInputItemDtlID='" & Trim(dtItemDtl.Rows(j).Item("VPOItemProcessID")) & "'")
                        If dr_chl.Length > 0 Then
                            For C = 0 To dr_chl.Length - 1
                                If C > 0 Then Response.Write("<br>")
                                Response.Write("<a href=javascript:jsCallMasterForm('STOCKTRANX','" & Trim(dr_chl(C).Item("pRowID")) & "','302021000','" & IIf(strVPOTypeID = "31", "14", "31") & "') >" & IIf(Trim(dr_chl(C).Item("ChallanRefNo")) <> "", Trim(dr_chl(C).Item("ChallanRefNo")), Trim(dr_chl(C).Item("ChallanNo"))) & "</a>")
                            Next
                        End If
                        'Response.Write("<a href=javascript:jsCallMasterForm('STOCKTRANX','" & Trim(dtItemDtl.Rows(j).Item("ChallanHdrID")) & "','302021000','" & IIf(strVPOTypeID = "31", "14", "31") & "') >" & Trim(dtItemDtl.Rows(j).Item("ChallanRefNo")) & "</a>")
                    End If
                End If
                Response.Write("</td>")

                ' Accepted Qty
                Response.Write("<td align='right' width='90px;' valign='top' nowrap class='BorderRight BorderTop  yellow'>")
                ' Done Accepted Qty decimal 4 digit places On 15-May-2015 by Amit For Toram
                Response.Write("<input id='txtAcceptedQty_" & j & "' name='txtAcceptedQty_" & j & "' type='text' value='" & Math.Round(AcceptedQty, 4) & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;' />")
                Response.Write("</td>")

                ' Invoice Qty.
                Response.Write("<td align='right' width='90px;' valign='top' nowrap class='BorderRight BorderTop'>")
                ' Done Invoice Qty decimal 4 digit places On 15-May-2015 by Amit For Toram
                Response.Write("<input id='txtInvoiceQty_" & j & "' name='txtInvoiceQty_" & j & "' maxlength='10' onblur='javascript:CalculateAmount(); jsCheck(" & j & ")' type='text' value = '" & Math.Round(dtItemDtl.Rows(j).Item("InvoiceQty"), 4) & "' class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;' />")
                Response.Write("</td>")

                ' PO Item Price
                Response.Write("<td align='right' width='90px;' valign='top' nowrap class='BorderRight BorderTop'>")
                ' Done PO Item Price decimal 4 digit places On 15-May-2015 by Amit For Toram
                Response.Write("<input id='txtPOPrice_" & j & "' name='txtPOPrice_" & j & "' maxlength='10' onblur='javascript:CalculateAmount()' type='text' value = '" & Math.Round(dtItemDtl.Rows(j).Item("ItemPrice"), 4) & "' class='InputNoBorder questext2 XXSmall' readonly style='width:100%; text-align:Right; background-color: transparent;' />")
                Response.Write("</td>")

                ' Invoice Price
                Response.Write("<td align='right' width='90px;' valign='top' nowrap class='BorderRight BorderTop'>")
                ' Done Invoice Price decimal 4 digit places On 15-May-2015 by Amit For Toram
                Response.Write("<input id='txtInvoicePrice_" & j & "' name='txtInvoicePrice_" & j & "' maxlength='10'  onblur='javascript:CalculateAmount(); jsCheck(" & j & ")' type='text' value = '" & Math.Round(dtItemDtl.Rows(j).Item("InvoicePrice"), 4) & "' class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;' />")
                Response.Write("</td>")

                ' Total Amount
                Response.Write("<td align='right' width='90px;' valign='top' nowrap class='BorderRight BorderTop'>")
                ' Done Total Amount decimal 4 digit places On 15-May-2015 by Amit For Toram
                Response.Write("<input readonly id='txtTotalAmt_" & j & "' name='txtTotalAmt_" & j & "' type='text' value = '" & Math.Round(Val(dtItemDtl.Rows(j).Item("TotalAmt")), 4) & "' class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;' />")
                Response.Write("</td>")

                ' Remove
                Response.Write("<td align='center' valign='top' class='BorderTop XXSmall'>")
                Response.Write("<input type='checkbox' id='chkRemove_" & j & "' name='chkRemove_" & j & "' value='" & Trim(dtItemDtl.Rows(j).Item("pRowID")) & "|" & Trim(strPORef) & "' >")
                Response.Write("</td>")
                Response.Write("</tr>")
                'strPOID = Trim(dtItemDtl.Rows(j).Item("POID"))
                strPOID = Trim(dtItemDtl.Rows(j).Item("VPOID"))
                strItemID = Trim(dtItemDtl.Rows(j).Item("VPOItemDtlID"))
                strVPOItemProcessID = Trim(dtItemDtl.Rows(j).Item("VPOItemProcessID"))
            Next

            ' ========================================================================================================
            Response.Write("</table>")
            Response.Write("</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td valign=middle align=center colspan='5' class='BorderTop XXSmall BorderRightWhite'>&nbsp;&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region " Display Taxes Calculation "
        Protected Sub DisplayHTMLTaxesCal(ByVal sSectionName As String)
            Dim intShowNoShow As FrontCommon.FormContentShow
            intShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "VPOInvoiceCalculation")
            Response.Write("<table name='VPOInvoiceCalculation_TBL' id='VPOInvoiceCalculation_TBL' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' -- Item Header --------------------------------------
            Response.Write("<tr class='silver' height='22'>")

            Response.Write("<td colspan='2' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & "VPOInvoiceCalculation" & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImgVPOInvoiceCalculation' id='exImgVPOInvoiceCalculation' />")
            Response.Write("&nbsp;<a id='aVPOInvoiceCalculation' name='aVPOInvoiceCalculation' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPOInvoiceCalculation" & Chr(34) & ", true)'>")
            Response.Write("Invoice Calculation</a>")
            Response.Write("</td>")

            Response.Write("<td " _
                            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                            & " colspan='3' align='right' class='BorderTopSilver'>&nbsp;")

            Response.Write("</td>")



            Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")

            Response.Write("</tr>")

            Response.Write("<tr id='exVPOInvoiceCalculation' name='exVPOInvoiceCalculation' " _
                           & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("<td colspan='6' width='100%' valign='top' class='BorderBottomSilver BorderRightSilver' >")

            Response.Write("<table width='100%' border='0' cellspacing='0' cellpadding='0'><tr><td width='100%' align='center' valign='top'>")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            Response.Write("<tr height='22'>")

            Response.Write("<td colspan='2'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImg" & sSectionName & "' id='exImg" & sSectionName & "' />")



            Response.Write("&nbsp;<a id='txtCal' name='txtCal' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' style='Font-Weight:" & IIf(intShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";'>")
            Response.Write("Taxes Calculation</a>")
            Response.Write("</td>")



            Response.Write("<td id='ex" & sSectionName & "' name='ex" & sSectionName & "' " _
                            & " style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                            & " colspan='2' align='right' class=''>&nbsp;")

            Response.Write("</td>")

            Response.Write("<td align='right' valign='top'>")

            Response.Write("<input type='hidden' name='hdID_" & sSectionName & "' id='hdID_" & sSectionName & "' />")
            Response.Write("<input type='hidden' name='hdTxt_" & sSectionName & "' id='hdTxt_" & sSectionName & "' />")
            Response.Write("<input type='hidden' name='hdSave_" & sSectionName & "' id='hdSave_" & sSectionName & "' />")

            Response.Write("<input type='button' name='btnSelected_" & sSectionName & "' id='btnSelected_" & sSectionName & "' " _
                              & " onclick='Section_HelpSelected(" & Chr(34) & sSectionName & Chr(34) & ")' style='width:0px;height:0px;visibility:hidden;' />")

            Response.Write("<img title='Add New' style='cursor: pointer' onclick='javascript:jsOpenHelp(" & Chr(34) & "1022" & Chr(34) & "," & Chr(34) & "hdTxt_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "hdID_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "btnSelected_" & sSectionName & "" & Chr(34) & ")' " _
                   & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                   & " alt='Select Taxes Type' name='imgHelp' />&nbsp;")


            Response.Write("<img title='Configuration' style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & "115" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                & " alt='Configure Taxes' name='imgHelp' />")

            Response.Write("</tr>")



            Response.Write("<tr id='ex" + sSectionName + "' name='ex" + sSectionName + "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")

            Response.Write("<td nowrap colspan = '6' align='left' valign='top'>")

            Response.Write("<table id='TBL_" + sSectionName + "' name='TBL_" + sSectionName + "' cellspacing='0' cellpadding='1' width='100%' border='0'></table> ")

            Response.Write("</td>")

            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("<br>")

            Response.Write("</td></tr></table>")


            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr id='exVPOInvoiceCalculation' name='exVPOInvoiceCalculation' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")
            Response.Write("<td colspan='6' width='100%' class='BorderLeftSilver BorderRightSilver yellow Bold'>")


            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'><tr height='22px'>")
            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            'TotalValue = IIf(strVPOTypeID = "31", CalculateTotalAmount(), 0)
            Response.Write("&nbsp;Total Amount:<input id='txtTotalCost' name='txtTotalCost' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            Response.Write("&nbsp;Total Tax:<input id='txtVPOTotalTax' name='txtVPOTotalTax' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")


            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            Response.Write("&nbsp;Net Amount:<input id='txtValueTotalAmount' name='txtValueTotalAmount' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            'Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            'Response.Write("&nbsp;Advance:<input id='txtVPOAdvance' name='txtVPOAdvance' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            'Response.Write("</td>")

            'Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            'Response.Write("&nbsp;Due Amount:<input id='txtVPODueAmt' name='txtVPODueAmt' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            'Response.Write("</td>")
            Response.Write("</tr></table>")

            Response.Write("</td>")

            Response.Write("</tr>")
            Response.Write("<tr >")
            Response.Write("<td colspan='6' width='100%' class='BorderTopSilver'>")
            Response.Write("</td></tr>")

            Response.Write("</table>")
            Response.Write("<br><br>")
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnHdrDirty, blnDtlDirty As Boolean

            ' ============== Get Values ============================================================================
            ' -- Get Form Values to Datatables ----------------------------------------------
            blnDtlDirty = GetItemDetails()
            blnHdrDirty = GetInvoiceHeader()

            ' -- Server side Validation -----------------------------------------------------
            'strQry = " Select pRowID From VPOInvoiceHdr " & _
            '        " Where pRowID <> '" & strpRowID & "' " & _
            '        "       And VPOID " & IIf(Trim(dtHdr.Rows(0).Item("VPOID")) = "", " is null", " = '" & dtHdr.Rows(0).Item("VendorID") & "'") & " " & _
            '        "       And InvoiceNo = '" & Replace(dtHdr.Rows(0).Item("InvoiceNo"), "'", "''") & "' "
            'DataSet = CommonFxn.GetData(strQry)
            'If DataSet.Tables(0).Rows.Count > 0 Then
            '    ErrorCode2Msg("Duplicate Invoice !")
            '    Exit Sub
            'End If
            ' -------------------------------------------------------------------------------

            ' Generate Invoice No Auto Genearted through company and vendor(Supplier, Jobworker, Processor And Production Unit)
            'If blnInvNoAutoGenerate < 1 Then
            '    If Not CommonFxn.CodeGenerationLogic.GenerateNumber("69", strpRowID) Then
            '        CommonFxn.ExecuteQuery("Rollback Tran")
            '        ErrorCode2Msg("Could not Generate " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~69~69")) & "!!")
            '        Exit Sub
            '    End If
            'End If

            ' ----- Do not allow duplicate InvoiceNo by Mohit on 29 jan 2016 -----
            If Replace(Trim(dtHdr.Rows(0).Item("InvoiceNo")), "'", "''") <> "" Then
                strQry = " Select pRowID From VPOInvoiceHdr " & _
                       " Where InvoiceNo = '" & Replace(Trim(dtHdr.Rows(0).Item("InvoiceNo")), "'", "''") & "' " & _
                       " And CompanyID = '" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "'" & _
                       " And VendorID = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", " Is Null ", " '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "'") & _
                       " And pRowID <> '" & strpRowID & "'"
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Duplicate Invoice No. " & Replace(Trim(dtHdr.Rows(0).Item("InvoiceNo")), "'", "''") & "!")
                    Exit Sub
                End If
            End If
            ' --------------------------------------------------------------------

            ' ============== Save Values ===========================================================================
            ' -- Save Invoice ---------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            If blnHdrDirty Or blnDtlDirty Then
                strQry = " Update VPOInvoiceHdr set " & _
                        " VendorInvoiceNo = '" & Replace(Trim(dtHdr.Rows(0).Item("VendorInvoiceNo")), "'", "''") & "', " & _
                        " InvoiceNo = '" & Replace(Trim(dtHdr.Rows(0).Item("InvoiceNo")), "'", "''") & "', " & _
                        " InvoiceDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvoiceDate"), intDtFormat), intDtFormat) & ", " & _
                        " VPOID = " & IIf(Trim(dtHdr.Rows(0).Item("VPOID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VPOID") & "'") & ", " & _
                        " OrderType = " & IIf(Trim(dtHdr.Rows(0).Item("OrderTypeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("OrderTypeID") & "'") & ", " & _
                        " CompanyID = " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CompanyID") & "'") & ", " & _
                        " VendorID = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                        " Status = '" & dtHdr.Rows(0).Item("status") & "', recEnable=1, recDirty=1, recDt=getdate(), recUser = '" & CommonFxn.User.ID & "', " & _
                        " TaxAmount = " & Val(dtHdr.Rows(0).Item("TaxAmount")) & ", Remarks = '" & dtHdr.Rows(0).Item("Remarks") & "' " & _
                        " Where pRowID =  '" & strpRowID & "' "
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation, InvoiceNo = " & Replace(Trim(dtHdr.Rows(0).Item("InvoiceNo")), "'", "''") & "", "VPOInvoiceHdr") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Invoice Header Information !!")
                    Exit Sub
                End If
            End If

            ' -- Save Item Details ----------------------------------------------------------
            If blnDtlDirty Then
                If Not SaveItemDetails() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If

            If Not GetAndInsertPOItems() Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            'Tax Calculation Insert Update----------------------------------------------------------By AMit
            If Get_TaxCalculation(strpRowID) Then
                If Not Save_TaxCalculation(strpRowID) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            'Tax Calculation Insert Update----------------------------------------------------------By AMit

            CommonFxn.ExecuteQuery("Commit Tran")

            ' ============== Save Values ===========================================================================
            LoadDataTables()
            intCloseMe = IIf(UCase(sender.id) = "BTNCANCEL", 1, 0)
            blnRefresh = True
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#Region "Update Status"
        ' Update Status
        Private Function UpdateInvoiceStatus(ByVal strProwID As String, ByVal strStatus As String) As String
            If Trim(strStatus) = 70 Then
                strQry = " UPDATE VPOInvoiceHdr SET " & _
               " Status = '" & strStatus & "', " & _
               " ApprovedBy='" & CommonFxn.User.ID & "'" & _
               " WHERE pRowID = '" & Trim(strProwID) & "' "
            Else
                strQry = " UPDATE VPOInvoiceHdr SET " & _
              " Status = '" & strStatus & "' " & _
              " WHERE pRowID = '" & Trim(strProwID) & "' "
            End If
           

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                'CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Invoice Status!!")
                Return False
            End If
            Return ""
        End Function
        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnCancel.ServerClick, btnHold.ServerClick, btnRework.ServerClick, btnApprove.ServerClick
            Dim strErrMsg As String
            strErrMsg = UpdateInvoiceStatus(strpRowID, IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNCLOSE", "65", IIf(UCase(sender.id) = "BTNHOLD", "20", IIf(UCase(sender.id) = "BTNAPPROVE", "70", "00")))))

            If Trim(strErrMsg) <> "" Then
                ErrorCode2Msg(strErrMsg)
                Exit Sub
            End If

            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadDataTables()
            blnRefresh = True
        End Sub
#End Region

#Region " Delete Invoices "
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strTemp As String
            strTemp = POFxn.RemoveNewInvoice(strpRowID)
            ErrorCode2Msg(strTemp)
            intCloseMe = IIf(Trim(strTemp) <> "", 0, 1)
            blnRefresh = Trim(strTemp) = ""
        End Sub
#End Region

#Region " Save Taxes of Invoices"
        Private Function Get_TaxCalculation(ByVal strpRowIDHdr As String) As Boolean
            Dim A As Integer
            Dim sTaxStr, sMainArr(), sSubArr() As String
            Dim dr(), Ndr As DataRow : Dim blnDirty As Boolean
            sTaxStr = ""
            sTaxStr = Trim(Request("hdSave_" & strTaxesCalculation & ""))
            If sTaxStr = "" Then Return False
            sMainArr = Split(sTaxStr, "|")
            For A = 0 To sMainArr.Length - 1
                If sMainArr(A) = "" Then Continue For
                sSubArr = sMainArr(A).Split("~")
                If sSubArr.Length < 6 Then Continue For
                dr = dt_TaxCalculation.Select("Row_ID = '" & sSubArr(1) & "'")
                If dr.Length < 1 Then
                    Ndr = dt_TaxCalculation.NewRow()
                    Ndr("Row_ID") = "N_W" & A

                    Ndr("InvoiceHdrID") = strpRowIDHdr
                    Ndr("TaxHeadID") = Trim(sSubArr(2))
                    Ndr("SeqNo") = A + 1
                    Ndr("TaxFormulaType") = Val(sSubArr(3))
                    Ndr("TaxFormulaValue") = Val(sSubArr(4))
                    Ndr("TaxCalculateValue") = Val(sSubArr(5))
                    Ndr("recEnable") = Val(sSubArr(0))
                    Ndr("recDirty") = 1
                    dt_TaxCalculation.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("SeqNo") = A + 1
                    dr(0).Item("TaxFormulaType") = Val(sSubArr(3))
                    dr(0).Item("TaxFormulaValue") = Val(sSubArr(4))
                    dr(0).Item("TaxCalculateValue") = Val(sSubArr(5))
                    dr(0).Item("recEnable") = Val(sSubArr(0))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If


            Next

            Return blnDirty
        End Function
        Private Function Save_TaxCalculation(ByVal sInvoiceHdrID As String) As Boolean
            Dim i, IsSelected As Integer
            Dim strQry, str_RowID, str_RowType, str_TaxRowID As String

            For i = 0 To dt_TaxCalculation.Rows.Count - 1
                str_RowID = Trim(dt_TaxCalculation.Rows(i).Item("Row_ID"))
                IsSelected = Val(dt_TaxCalculation.Rows(i).Item("recEnable"))
                If str_RowID.Length > 3 Then
                    str_RowType = str_RowID.Substring(0, 3)
                Else
                    str_RowType = "N_W"
                End If

                If str_RowType = "N_W" Then
                    If IsSelected < 1 Then Continue For
                    str_TaxRowID = CommonFxn.GenerateNewID("VPOInvoiceTaxDtl")
                    strQry = "Insert into VPOInvoiceTaxDtl (pRowID, LocID, InvoiceHdrID,TaxHeadID, SeqNo,TaxFormulaType,TaxFormulaValue,TaxCalculateValue, " & _
                       " recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                       " Values( '" & str_TaxRowID & "', " & _
                       " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                       " '" & sInvoiceHdrID & "'," & _
                       " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadID")) & "'," & _
                       " " & Val(dt_TaxCalculation.Rows(i).Item("SeqNo")) & ", " & _
                       " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaType")) & "', " & _
                       " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaValue")) & "', " & _
                        " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxCalculateValue")) & "', " & _
                       " 1, 1, getDate()," & _
                       " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Tax Calculation Head!")
                        Return False
                    End If
                Else
                    str_TaxRowID = Trim(dt_TaxCalculation.Rows(i).Item("Row_ID"))
                    If IsSelected = 1 Then

                        If dt_TaxCalculation.Rows(i).Item("recDirty") < 1 Then Continue For

                        strQry = "Update VPOInvoiceTaxDtl Set " & _
                            " SeqNo = " & dt_TaxCalculation.Rows(i).Item("SeqNo") & ", " & _
                            " TaxFormulaType = " & dt_TaxCalculation.Rows(i).Item("TaxFormulaType") & ", " & _
                            " TaxFormulaValue = " & dt_TaxCalculation.Rows(i).Item("TaxFormulaValue") & ", " & _
                            " TaxCalculateValue = " & dt_TaxCalculation.Rows(i).Item("TaxCalculateValue") & ", " & _
                            " recEnable=1, recDirty=1,recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(InvoiceHdrID,'') = '" & sInvoiceHdrID & "'" & _
                            " And pRowID ='" & Trim(str_TaxRowID) & "' "


                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Tax Calculation Head!")
                            Return False
                        End If

                    Else
                        strQry = "Delete From VPOInvoiceTaxDtl  Where Isnull(InvoiceHdrID,'') = '" & sInvoiceHdrID & "' And pRowID ='" & Trim(str_TaxRowID) & "'  "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete Tax Calculation Head!")
                            Return False
                        End If

                    End If


                End If

            Next
            Return True
        End Function
#End Region
#End Region

#Region " Get & Save Item Details "
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtHdr.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtHdr.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If dtHdr.Rows(0).Item(strFieldName) <> strObjectValue Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function

        Private Function GetInvoiceHeader() As Boolean
            Dim blnDirty, blnInvDtDirty As Boolean
            Dim TempArr(2) As String

            ' ---- Invoice Date -----------------------------------------------
            blnInvDtDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InvoiceDate", Request("txtInvDate"), blnInvDtDirty, "D")
            blnDirty = GetOneValuesToOneField("InvoiceNo", Request("txtInvNo"), blnDirty)
            blnDirty = GetOneValuesToOneField("VendorInvoiceNo", Request("txtAssoInvNo"), blnDirty)
            blnDirty = GetOneValuesToOneField("TaxAmount", Val(Request("txtVPOTotalTax")), blnDirty)
            blnDirty = GetOneValuesToOneField("Remarks", Trim(Request("txtRemarks")), blnDirty)

            GetInvoiceHeader = blnDirty
        End Function

        Private Function SaveItemDetails() As Boolean
            Dim intloop As Integer
            Dim OrderType As String
            OrderType = Trim(dtHdr.Rows(0).Item("OrderTypeID"))

            For intloop = 0 To dtItemDtl.Rows.Count - 1
                If Trim(dtItemDtl.Rows(intloop).Item("pRowID")) <> "" Then    ' Insert
                    If dtItemDtl.Rows(intloop).Item("RemoveFlag") = 0 Then   ' Update
                        strQry = "Update VPOInvoicePODtl set " & _
                           " /*ReceivedQty = " & Val(dtItemDtl.Rows(intloop).Item("ReceivedQty")) & ",*/ " & _
                           " InvoiceQty = " & Val(dtItemDtl.Rows(intloop).Item("InvoiceQty")) & ", " & _
                           " InvoicePrice = " & Val(dtItemDtl.Rows(intloop).Item("InvoicePrice")) & ", " & _
                           " TotalAmt = " & Val(dtItemDtl.Rows(intloop).Item("TotalAmt")) & ", " & _
                           " recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' "

                        strQry &= " Where pRowID = '" & dtItemDtl.Rows(intloop).Item("pRowID") & "' "

                        If CommonFxn.ExecuteQuery(strQry, dtItemDtl.Rows(intloop).Item("pRowID"), "Updation", "VPOInvoicePODtl") < 0 Then
                            ErrorCode2Msg("Could not Update the Detail record(s)!")
                            'CommonFxn.ExecuteQuery("RollBack Tran")
                            Return False
                        End If

                    Else                                            ' Delete Invoice PO Details
                        strQry = "Delete VPOInvoicePODtl " & _
                             " Where pRowID='" & Trim(dtItemDtl.Rows(intloop).Item("pRowID")) & "'"
                        If CommonFxn.ExecuteQuery(strQry, dtItemDtl.Rows(intloop).Item("pRowID"), "Deletion of VPOInvoicePoDtl", "VPOInvoicePoDtl") < 0 Then
                            ErrorCode2Msg("Could not Delete the Detail record(s)!")
                            'CommonFxn.ExecuteQuery("RollBack Tran")
                            Return False
                        End If
                    End If

                End If
                'Update Shipped Qty in VPOItemDtl
                If ("_01_11_31_36_").IndexOf(OrderType) > 0 Then
                    If Not SetShippedVPOQty(Trim(dtItemDtl.Rows(intloop).Item("VPOItemDtlID")), OrderType, Trim(dtItemDtl.Rows(intloop).Item("VPOItemProcessID"))) Then
                        ErrorCode2Msg("Could not update Shipped Qty Details")
                        'CommonFxn.ExecuteQuery("RollBack Tran")
                        Return False
                    End If
                End If
                'Update Shipped Qty in VPOItemDtl
            Next
            Return True
        End Function

        Private Function GetItemDetails() As Boolean
            Dim intCounter As Integer
            Dim arrRow(), arr() As String
            Dim drDetail() As DataRow
            Dim dblTotalGoodsValue As Double

            If Trim(Request("hdDtlValues")) = "" Then Return False
            arrRow = Split(Trim(Request("hdDtlValues")), "~")
            If IsNothing(arrRow) Then Return False

            dblTotalGoodsValue = 0
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "|")
                If arr.Length < 11 Then ReDim Preserve arr(10)
                drDetail = dtItemDtl.Select("pRowID='" & Trim(arr(0)) & "' ")

                If drDetail.Length > 0 Then
                        drDetail(0).Item("InvoiceQty") = Val(arr(1))
                        drDetail(0).Item("InvoicePrice") = Val(arr(2))
                        drDetail(0).Item("TotalAmt") = Val(arr(3))
                        drDetail(0).Item("RemoveFlag") = Val(arr(4))
                    'If GetSizeDetails(drDetail(0)) Then GetItemDetails = True
                    'If Val(arr(8)) < 1 Then dblTotalGoodsValue += (drDetail(0).Item("ShippedQty") * IIf(drDetail(0).Item("AvgPrice") > 0, drDetail(0).Item("AvgPrice"), drDetail(0).Item("NetPrice")))
                End If
            Next
            Return True
        End Function

        Private Function GetAndInsertPOItems() As Boolean
            Dim intLoop As Integer
            Dim strQry, strpNewRowID, strPOItem, intNewPOItemHdrID, arrPOItemIds(), arr() As String
            Dim dtTemp As DataTable
            Dim OrderType As String
            OrderType = Trim(dtHdr.Rows(0).Item("OrderTypeID"))
            strpNewRowID = ""
            strPOItem = Trim(Request("hdAddPOItemID"))
            If Trim(strPOItem) = "" Then Return True

            arrPOItemIds = strPOItem.Split("|")
            If IsNothing(arrPOItemIds) Then Return True

            intNewPOItemHdrID = ""
            For intLoop = 0 To arrPOItemIds.Length - 1
                arr = Split(Trim(arrPOItemIds(intLoop)), "~")
                If arr.Length < 6 Then ReDim Preserve arr(2)
                If Trim(arr(0)) <> "" Then
                    dtTemp = GetChallanDtl(Trim(arr(0)), Trim(arr(6)))
                    If Not dtTemp Is Nothing Then
                        For i = 0 To dtTemp.Rows.Count - 1
                            strpNewRowID = CommonFxn.GenerateNewID("VPOInvoicePODtl")
                            strQry = " Insert into VPOInvoicePODtl ( pRowID, LocID,  InvoiceHdrID, VPOItemDtlID, " & _
                                     " VPOHdrID, ItemID, ReceivedQty, OrderQty, ItemPrice, InvoiceQty, InvoicePrice, " & _
                                     " recEnable, recDirty, recAddUser, recAddDt, recUser, recDt,VPOItemProcessID, ChallanHdrID) " & _
                                     " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                     " '" & strpRowID & "', '" & Trim(arr(0)) & "', " & _
                                     " '" & Trim(arr(1)) & "', '" & Trim(arr(2)) & "', " & Val(dtTemp.Rows(i).Item("AcceptedQty")) & ", " & _
                                     " " & Val(arr(3)) & ", " & Val(arr(4)) & ", " & Val(dtTemp.Rows(i).Item("AcceptedQty")) & ", " & Val(arr(4)) & ", 1, 1, " & _
                                     " '" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate(),'" & Trim(arr(6)) & "', " & _
                                     " '" & Trim(dtTemp.Rows(i).Item("ChallanHdrID")) & "'" & _
                                     " )"
                            If CommonFxn.ExecuteQuery(strQry, strpNewRowID, "Insertion", "VPOInvoicePODtl") < 0 Then
                                ErrorCode2Msg("Could not update Item details")
                                Return False
                            End If
                        Next
                    End If
                    'If Trim(intNewPOItemHdrID) = "" Then intNewPOItemHdrID = Trim(arr(0))
                    'strpNewRowID = CommonFxn.GenerateNewID("VPOInvoicePODtl")
                    'strQry = " Insert into VPOInvoicePODtl ( pRowID, LocID,  InvoiceHdrID, VPOItemDtlID, " & _
                    '         " VPOHdrID, ItemID, ReceivedQty, OrderQty, ItemPrice, InvoiceQty, InvoicePrice, " & _
                    '         " recEnable, recDirty, recAddUser, recAddDt, recUser, recDt,VPOItemProcessID) " & _
                    '         " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    '         " '" & strpRowID & "', '" & Trim(arr(0)) & "', " & _
                    '         " '" & Trim(arr(1)) & "', '" & Trim(arr(2)) & "', " & Val(arr(5)) & ", " & _
                    '         " " & Val(arr(3)) & ", " & Val(arr(4)) & ", " & Val(arr(5)) & ", " & Val(arr(4)) & ", 1, 1, " & _
                    '         " '" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate(),'" & Trim(arr(6)) & "' )"



                End If

                'Update Shipped Qty in VPOItemDtl
                If ("_01_11_31_36_").IndexOf(OrderType) > 0 Then
                    If Not SetShippedVPOQty(Trim(arr(0)), OrderType, Trim(arr(6))) Then
                        ErrorCode2Msg("Could not update Shipped Qty Details")
                        Return False
                    End If
                End If
                'Update Shipped Qty in VPOItemDtl

            Next
            Return True
        End Function

        Private Function SetShippedVPOQty(ByVal sVPOItemID As String, ByVal sOrderType As String, Optional ByVal sProcess_ID As String = "") As Boolean
            Dim sQuery As String = ""
            If sOrderType = "01" Then
                sQuery = "Update VPOItemDtl Set ShippedQty= "
                sQuery &= "("
                sQuery &= "Select Sum(Isnull(InvoiceQty,0)) from VPOInvoicePODtl Dtl "
                sQuery &= "Inner Join VPOInvoiceHdr Hdr on Hdr.pRowID=Dtl.InvoiceHdrID "
                sQuery &= "Where Dtl.recEnable=1 And Hdr.recEnable=1 And Hdr.OrderType='" & sOrderType & "' And  Isnull(Dtl.VPOItemDTLID,'')='" & sVPOItemID & "' "
                sQuery &= ") "
                sQuery &= "Where pRowID='" & Trim(sVPOItemID) & "'"
            ElseIf sOrderType = "11" Then
                sQuery = "Update VPOItemProcess Set ShippedQty= "
                sQuery &= "("
                sQuery &= "Select Sum(Isnull(InvoiceQty,0)) from VPOInvoicePODtl Dtl "
                sQuery &= "Inner Join VPOInvoiceHdr Hdr on Hdr.pRowID=Dtl.InvoiceHdrID "
                sQuery &= "Where Dtl.recEnable=1 And Hdr.recEnable=1 And Hdr.OrderType='" & sOrderType & "' And Isnull(Dtl.VPOItemDTLID,'')='" & sVPOItemID & "'  And Isnull(Dtl.VPOItemProcessID,'')='" & sProcess_ID & "' "
                sQuery &= ") "
                sQuery &= "Where pRowID='" & Trim(sProcess_ID) & "' And VPOItemDTLID='" & Trim(sVPOItemID) & "' "
            Else
                sQuery = "Update VPOOutputMaterialDtl Set ShippedQty= "
                sQuery &= "("
                sQuery &= "Select Sum(Isnull(InvoiceQty,0)) from VPOInvoicePODtl Dtl "
                sQuery &= "Inner Join VPOInvoiceHdr Hdr on Hdr.pRowID=Dtl.InvoiceHdrID "
                sQuery &= "Where Dtl.recEnable=1 And Hdr.recEnable=1 And Hdr.OrderType='" & sOrderType & "' And Isnull(Dtl.VPOItemDTLID,'')='" & sVPOItemID & "' And Isnull(Dtl.VPOItemProcessID,'')='" & sProcess_ID & "' "
                sQuery &= ") "
                sQuery &= "Where pRowID='" & Trim(sProcess_ID) & "' And VPOMRPRefID='" & Trim(sVPOItemID) & "' "
            End If
            If CommonFxn.ExecuteQuery(sQuery, sVPOItemID, "Updation", "VPOItemDtl") < 0 Then
                Return False
            End If
            Return True
        End Function

        Private Function GetChallanDtl(ByVal strPOID As String, ByVal strProcess_RowID As String) As DataTable
            ' ============== Load PO Item Details ==================================================================
            '------------Load PO Item details----------------------------
            Dim dsTemp As DataSet
            If strVPOTypeID = "01" Then
                strQry = " Select VPOItemDtlID,VPOHdrID,ItemID,ItemPrice,OrderQty,ISNULL(ShippedQty,0) As ShippedQty,ISNULL(AcceptedQty,0) As ActualReceived,(ISNULL(AcceptedQty,0)-ISNULL(ShippedQty,0)) As AcceptedQty, ChallanHdrID from ( " & _
                        " Select ISNULL(VIDtl.pRowID,'') As VPOItemDtlID, ISNULL(VIDtl.VPOHdrID,'') As VPOHdrID,ISNULL(VIDtl.ItemID,'') As ItemID,ISNULL(VIDtl.ShippedQty,0) As ShippedQty1, " & _
                        " ISNULL(VIDtl.ItemPrice,'') As ItemPrice,VPO.Status,Isnull(VPO.ApprovalStatus,0) As ApprovalStatus,ISNULL(VIDtl.OrderQty,0) As OrderQty,Sum(ISNULL((CPODtl.AcceptedQty),0)) As AcceptedQty, " & _
                        " CHdr.pRowID As ChallanHdrID, " & _
                        " ShippedQty = ISNULL((Select Sum(ISNULL(InvoiceQty,0)) As InvoicQty From VPOInvoicePODtl Where ChallanHdrID = CHdr.pRowID And VPOItemDtlID = ISNULL(VIDtl.pRowID,'')),0)" & _
                        " From VPOHdr VPO " & _
                        " Inner Join VPOItemDtl VIDtl On VIDtl.VPOHdrID = VPO.pRowID " & _
                        " Inner Join ChallanPODtl CPODtl On CPODtl.VPOItemDtlID = VIDtl.pRowID " & _
                        " Inner Join ChallanDtl CDtl On CDtl.pRowID = CPODtl.ChallanDtlID " & _
                        " Inner Join ChallanHdr CHdr On CHdr.pRowID = CDtl.ChallanHdrID " & _
                        " Where 1=1 And CHdr.Status='70' And CHdr.TrxType='11' And VIDtl.pRowID = '" & strPOID & "' " & _
                        " Group By ISNULL(VIDtl.pRowID,''),CHdr.pRowID,ISNULL(VIDtl.VPOHdrID,''),ISNULL(VIDtl.ItemID,''),ISNULL(VIDtl.ShippedQty,0),ISNULL(VIDtl.ItemPrice,''),VPO.Status,Isnull(VPO.ApprovalStatus,0),ISNULL(VIDtl.OrderQty,0) " & _
                        " ) As T Where ChallanHdrID not in (Select ChallanHdrID from VPOInvoicePODtl Where InvoiceHdrID = '" & strpRowID & "' And VPOItemDtlID = '" & strPOID & "')   "

            ElseIf strVPOTypeID = "11" Then
                strQry = " Select VPO.PR_RowID,VPO.ProcessID,PR_Rate As ItemPrice,VDTL_RowID As VPOItemDtlID,OrderQty,ShippedQty,VPO.VPOHdrID,VPO.VPODate,VPO.ItemID,VPO.IIVPONo, ISNULL(gmProc.MainDescr,'') As ProcessDescr,ISNULL(AcceptedQty,0) As ActualReceived, (ISNULL(AcceptedQty,0)-ISNULL(ShippedQty,0)) As AcceptedQty, ChallanHdrID  From (" & _
                        " Select VDTL.VPOHDRID,VPO.VPODate,VPO.VendorID,VPO.CompanyID,VDTL.pRowID As VDTL_RowID,Isnull(VDTL.OrderQty,0) As OrderQty,Isnull(PR.ShippedQty,0) As ShippedQty1,VDTL.ItemID,VPO.IIVPONo," & _
                        " RM.RMaterialID,PR.ProcessID,PR.pRowID As PR_RowID,Isnull(PR.Rate,0) As PR_Rate,Sum(Isnull(CPDtl.AcceptedQty,0)) As AcceptedQty, " & _
                        " CHdr.pRowID As ChallanHdrID, " & _
                        " ShippedQty = ISNULL((Select Sum(ISNULL(InvoiceQty,0)) As InvoicQty From VPOInvoicePODtl Where ChallanHdrID = CHdr.pRowID And VPOItemProcessID = '" & strProcess_RowID & "'),0)" & _
                        " from VPOItemProcess PR " & _
                        " Inner Join VPORawMaterial RM on RM.pRowID=PR.VPORawMatID " & _
                        " Inner Join VPOItemDtl VDTL on VDTL.pRowID=RM.VPOItemDtlID " & _
                        " Inner Join VPOHDR VPO on VPO.pRowID=VDTL.VPOHDRID " & _
                        " Inner Join  ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=VDTL.pRowID " & _
                        " Inner Join  ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID  " & _
                        " Inner Join Challanhdr CHdr on CHdr.pRowID=CDtl.ChallanhdrID  " & _
                        " Where  CHdr.Status='70' And CHdr.TrxType='13' And Isnull(VPO.ApprovalStatus,0)>0 And VPO.Status=(Case When Isnull(ApprovalStatus,0)=1 Then '20' Else '70' End) And PR.pRowID = '" & strProcess_RowID & "' " & _
                        " Group By VDTL.VPOHDRID,CHdr.pRowID,VPO.VPODate,VPO.VendorID,VPO.CompanyID,VDTL.pRowID,Isnull(VDTL.OrderQty,0),Isnull(PR.ShippedQty,0),VDTL.ItemID,VPO.IIVPONo, " & _
                        " RM.RMaterialID,PR.ProcessID,PR.pRowID,PR.Rate,Isnull(VDTL.ShippedQty,0)  " & _
                        " /*Having (Sum(Isnull(CPDtl.AcceptedQty,0))-Isnull(PR.ShippedQty,0))>0*/) As  VPO " & _
                        " Inner Join GenMst gmProc On gmProc.pGenRowID = VPO.ProcessID And GenID = '045' And numVal3 = 8  " & _
                        " Where ChallanHdrID not in (Select ChallanHdrID from VPOInvoicePODtl Where InvoiceHdrID = '" & strpRowID & "' And VPOItemDtlID = '" & strPOID & "' And VPOItemProcessID = '" & strProcess_RowID & "') Order By PR_RowID "
            ElseIf strVPOTypeID = "31" Or strVPOTypeID = "36" Then
                strQry = " Select VPO.pRowID As VPOHdrID,Isnull(VPO.IIVPONO,'') As IIVPONO,VPO.VPOTypeID,VPO.VendorID,VPO.CompanyID,VPO.VPODate,Isnull(VPO.PActivity,'') As PActivityID, " & _
                         " CS.POMRPHdrID As MRPNO,Ref.pRowID As VPOItemDtlID,VOut.pRowID As PR_RowID ,VOut.MaterialID As ItemID,Isnull(VOut.Qty,0) As OrderQty,CHdr.TrxType,Isnull(VOut.ShippedQty,0) As ShippedQty,Isnull(Ref.Rate,0) As ItemPrice, " & _
                         " Sum(Isnull(CPDTL.AcceptedQty,0)) As ActualReceived, " & _
                         " CHdr.pRowID As ChallanHdrID, " & _
                         " AcceptedQty = Sum(Isnull(CPDTL.AcceptedQty,0)) - ISNULL((Select Sum(ISNULL(InvoiceQty,0)) As InvoicQty From VPOInvoicePODtl Where ChallanHdrID = CHdr.pRowID And VPOItemProcessID = '" & strProcess_RowID & "'),0) " & _
                         " from VPOHdr VPO " & _
                         " Inner Join VPOMRPRef Ref on Isnull(Ref.VPOHdrID,'')=VPO.pRowID " & _
                         " Inner Join VPOOutputMaterialDtl VOut on Isnull(VOut.VPOMRPRefID,'')=Ref.pRowID " & _
                         " Inner Join POMRPCostSheet CS on CS.pRowID=Ref.MRPCostSheetID " & _
                         " Inner Join ChallanPODtl CPDTL on Isnull(CPDTL.VPOInputItemDtlID,'')=VOut.pRowID " & _
                         " Inner Join  ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID  " & _
                         " Inner Join Challanhdr CHdr on CHdr.pRowID=CDtl.ChallanhdrID  " & _
                         " Where CHdr.Status='70' And CHdr.TrxType='" & IIf(strVPOTypeID = "31", "14", "31") & "' And Isnull(ApprovalStatus,0)>0 And VPO.Status=(Case When Isnull(ApprovalStatus,0)=1 Then '20' Else '70' End) And VOut.pRowID='" & strProcess_RowID & "' And VPO.VPOTypeID='" & strVPOTypeID & "' And Ref.recEnable=1  " & _
                         " And ChallanHdrID not in (Select ChallanHdrID from VPOInvoicePODtl Where InvoiceHdrID = '" & strpRowID & "' And VPOItemDtlID = '" & strPOID & "' And VPOItemProcessID = '" & strProcess_RowID & "') " & _
                         " Group By VPO.pRowID,CHdr.pRowID,Isnull(VPO.IIVPONO,''),VPO.VPOTypeID,VPO.VendorID,VPO.CompanyID,VPO.VPODate,VPO.PActivity,CS.POMRPHdrID,Ref.pRowID, " & _
                         " VOut.pRowID,VOut.MaterialID,VOut.Qty,Isnull(VOut.ShippedQty,0),CHdr.TrxType,Isnull(Ref.Rate,0) " & _
                         " /*Having (Sum(Isnull(CPDtl.AcceptedQty,0))-Isnull(VOut.ShippedQty,0))>0*/  " & _
                         " Order By PR_RowID"

            ElseIf strVPOTypeID = "41" Then
                strQry = " Select ISNULL(CDtl.pRowID,'') As VPOItemDtlID, ISNULL(CDtl.ChallanHdrID,'') As VPOHdrID, ISNULL(CDtl.ItemID,'') As ItemID, IsNull(CDtl.AcceptedQty,0) As OrderQty,IsNull(CDtl.AcceptedQty,0) As ActualReceived, " & _
                        " ISNULL(CDtl.Rate,'') As ItemPrice, CHdr.pRowID As ChallanHdrID " & _
                        " From ChallanHdr CHdr Inner Join ChallanDtl CDtl On CDtl.ChallanHdrID = CHdr. pRowID " & _
                        " Where CHdr.pRowID = '" & strPOID & "' " & _
                        " Order By CDtl.pRowID "

            End If
            dsTemp = CommonFxn.GetData(strQry)
            If Not dsTemp Is Nothing And dsTemp.Tables.Count > 0 Then
                Return dsTemp.Tables(0)
            Else : Return Nothing
            End If
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.VPOInvoiceEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('VPOINVOICEENTRY', VPOInvoiceEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ---------------------------------------------------------------------- 

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            'sbScript.Append("function TotalAmount() { " & vbNewLine)
            'sbScript.Append("var orderQty, sorderQty, itemPrice, sitemPrice, totalAmt, totalAmtID; " & vbNewLine)
            'sbScript.Append("for (i = 0; i < " & dtItemDtl.Rows.Count & " ; i++) { " & vbNewLine)
            'sbScript.Append("   sorderQty = GetValueByID('txtInvoiceQty_' + i);  " & vbNewLine)
            'sbScript.Append("   orderQty = sorderQty.replace(',', ''); " & vbNewLine)
            'sbScript.Append("   sitemPrice = GetValueByID('txtInvoicePrice_' + i); " & vbNewLine)
            'sbScript.Append("   itemPrice = sitemPrice.replace(',', ''); " & vbNewLine)
            'sbScript.Append("   totalAmt = orderQty * itemPrice; " & vbNewLine)
            'sbScript.Append("   totalAmtID = 'txtTotalAmt_' + i " & vbNewLine)
            'sbScript.Append("SetValueByID('txtTotalAmt_' + i, '', totalAmt.toFixed(2)); " & vbNewLine)
            'sbScript.Append("CalculateAmount()" & vbNewLine)
            'sbScript.Append("} " & vbNewLine)
            'sbScript.Append("} " & vbNewLine)


            '' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pLoad() { " & vbNewLine)
            If blnRefresh Then
                sbScript.Append("   SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            End If
            If intCloseMe = 1 Then
                sbScript.Append("   CloseME();" & vbNewLine)
                sbScript.Append("   return;" & vbNewLine)
            End If

            If IsPOCommodity Then
                'sbScript.Append("   ShowCommoditySummary();" & vbNewLine)
                sbScript.Append("   CalcNetWeight(" & dtItemDtl.Rows.Count - 1 & ");" & vbNewLine)
            End If

            'sbScript.Append("TotalAmount()" & vbNewLine)
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight - 20, true);" & vbNewLine)
            End If
            sbScript.Append("}	 " & vbNewLine)
            '' ----------------------------------------------------------------------

            'For Grand Total
            sbScript.Append("function CalculateAmount() { " & vbNewLine)
            sbScript.Append("var TAmt = 0,sorderQty=0,sitemPrice=0,totalAmt=0; " & vbNewLine)


            sbScript.Append("for (var i = 0; i < " & dtItemDtl.Rows.Count & " ; i++) { " & vbNewLine)

            sbScript.Append("  sorderQty = getNumeric(GetValueByID('txtInvoiceQty_' + i));" & vbNewLine)
            sbScript.Append("  sitemPrice = getNumeric(GetValueByID('txtInvoicePrice_' + i)); " & vbNewLine)

            sbScript.Append("  totalAmt = getNumeric(sorderQty) * getNumeric(sitemPrice); " & vbNewLine)

            sbScript.Append("  SetValueByID('txtTotalAmt_' + i, '', roundfloat(totalAmt,4)); " & vbNewLine) ' round off till 4 digit - Added By Amit On 16-May-2015 Told by Toram
            sbScript.Append("  TAmt+=getNumeric(roundfloat(totalAmt,4)); " & vbNewLine)  ' round off till 4 digit - Added By Amit On 16-May-2015 Told by Toram

            sbScript.Append("} " & vbNewLine)
            sbScript.Append("SetValueByID('txtTotalCost', '', roundfloat(TAmt,2)); " & vbNewLine)
            sbScript.Append("  CommonCalculation('TaxesCalculation'); ")
            sbScript.Append("} " & vbNewLine)



            'sbScript.Append("function CalculateAmount(Type,iRow) { " & vbNewLine)
            'sbScript.Append("var amt = 0; " & vbNewLine)
            'sbScript.Append("var i, str = 0, Amount= 0; " & vbNewLine)
            'sbScript.Append("")
            'sbScript.Append("for (i = 0; i < " & dtItemDtl.Rows.Count & " ; i++) { " & vbNewLine)
            'sbScript.Append("   amt = getNumeric(GetValueByID('txtTotalAmt_' + i)); " & vbNewLine)
            'sbScript.Append("   Amount = Amount + getNumeric(amt); " & vbNewLine)
            'sbScript.Append("} " & vbNewLine)
            'sbScript.Append("SetValueByID('txtTotalCost', '', getNumeric(Amount.toFixed(2))); " & vbNewLine)
            'sbScript.Append("return true; " & vbNewLine)
            'sbScript.Append("")
            'sbScript.Append("} " & vbNewLine)

            ' For Checking Accepted Qty And Invoice Qty CalCulation Check
            'sbScript.Append("function jsCheck() { " & vbNewLine)
            'sbScript.Append("var invoiceQty, sInvoiceQty, acceptedQty, sAcceptedQty; " & vbNewLine)
            'sbScript.Append("for (i = 0; i < " & dtItemDtl.Rows.Count & " ; i++) { " & vbNewLine)
            'sbScript.Append("sInvoiceQty = GetValueByID('txtInvoiceQty_' + iRow); " & vbNewLine)
            'sbScript.Append("invoiceQty = sInvoiceQty.replace(',', ''); " & vbNewLine)
            'sbScript.Append("sAcceptedQty = GetValueByID('txtAcceptedQty_' + iRow); " & vbNewLine)
            'sbScript.Append("acceptedQty = sAcceptedQty.replace(',', ''); " & vbNewLine)
            'sbScript.Append("If (invoiceQty > acceptedQty) { " & vbNewLine)
            'sbScript.Append("alert('Invoice Qty Can not be greater than Accepted Qty!'); " & vbNewLine)
            'sbScript.Append("return; } " & vbNewLine)
            'sbScript.Append("} " & vbNewLine)
            'sbScript.Append("} " & vbNewLine)


            
            'sbScript.Append("jsCheck()" & vbNewLine)
            sbScript.Append(BuildClientSideScript_TaxCalcultion())


            ''---- Tax Calculation -------------------------------------By Amit
            sbScript.Append(" CalculateAmount(); " & vbNewLine)
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

        Protected Function BuildClientSideScript_TaxCalcultion() As String
            Dim i As Integer
            Dim strSomeScript, sPaymentModeArray, sPaymentModeValidation As String
            Page.ClientScript.RegisterClientScriptInclude("InvoiceTaxCalculation", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/AddOns/InvoiceTaxCalculation.js")
            strSomeScript = "" : sPaymentModeValidation = "" : sPaymentModeArray = ""

            ' --- Put Data --------------------------------------------------------------------------------- 

            strSomeScript = "SetVPOCalculationVar('" & strVPOTypeID & "','" & strTaxesCalculation & "','" & sPaymentModeArray & "','" & sPaymentModeValidation & "');" & vbNewLine

            If IsNothing(dt_TaxCalculation) Then Return ""
            If dt_TaxCalculation.Rows.Count > 0 Then
                For i = 0 To dt_TaxCalculation.Rows.Count - 1
                    strSomeScript &= "Section_Add('" & strTaxesCalculation & "',5,1,0, " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("recEnable")) & ", " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("Row_ID")) & "', " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadID")) & "', " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadName")) & "', " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaType")) & ", " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaValue")) & ", " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxCalculateValue")) & " " _
               & " );" & vbNewLine
                Next
            End If

            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            'strSomeScript &= "Material_01_SetIndex(Material_01_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
#End Region
    End Class

End Namespace
