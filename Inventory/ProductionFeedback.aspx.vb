Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class ProductionFeedback
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DataSet_Master As New DataSet
        Public dt_hdr, dt_dtl As DataTable
        Public strOptionID, strRemoveStatus, strQry, strSql, strCommunityID, strCaptionConfigPrefix, strAuditLog As String
        Public strDescrType, strParamString, strParamText, strVal, arrParamString() As String
        Public intOpenMode, intTotalPages, intSelectedPage, intPageSize, intLoadUserSelection, intDtFormat As Integer
        Public blnShowCommercialInfo, blnRefresh, blnAdd, blnEdit, blnView, IsPOApprovalEnabled, IsVPOApprovalEnabled As Boolean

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
            CommonFxn = Session("CommonFxn")
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Request("OpenMode")
            strParamString = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strParamText = FrontObject.FixURL(Trim(Request("ParamText")))

            If Not Page.IsPostBack Then txtSearch.Value = FrontObject.FixURL(Trim(Request("QuickSearchValue")))
            intLoadUserSelection = Val(Request("LoadUserSelection"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            '-- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("PRO_FeedBack", strParamText)

            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            '--------------------------------------------------------------

            If Not Page.IsPostBack Then
                BtnSearchGo_ServerClick(sender, e)
            End If

            'Set Button Parmission -----------------------------------------
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")
            'Set Button Parmission -----------------------------------------


            'Load Data ---------------------By Deepak
            If Not LoadData() Then Exit Sub
            'Load Data ---------------------By Deepak

            'ErrorCode2Msg()
            strDescrType = "Production Feedback"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender

            ' --------------------------------------------------------------
            BuildClientSideScript()

        End Sub


        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick

        End Sub
#End Region

#Region "Load Data"
        Public Function LoadData() As Boolean
            Dim strValue As String

            strSql = "Select ROW_NUMBER() OVER(ORDER BY MRP.pRowID DESC) AS RowNumber,"
            strSql &= "Co.DisplayName As Company,PO_Hdr.pRowID As PO_RowID,PO_Hdr.IIPONo As PO_IIPONo,PO_Hdr.Status As PO_Status,PO_IDtl.pRowID As PO_ItemRowID,MRP.pRowID As MRP_RowID,MRP.Status As MRP_Status, "
            strSql &= "Isnull(LTRIM(RTRIM(Item.ItemDescr)),'') As PO_ItemDescr,Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') As PO_ItemNo, "
            strSql &= "CS.pRowID As CS_RowID,CS.ComponentID As CS_ActivityID,Isnull(Activity.MainDescr,'') As CS_ActivityName, "
            strSql &= "V_Hdr.pRowID As VPO_RowID,V_Hdr.IIVPONo As VPO_IIVPONo "
            strSql &= "From POMRPCostSheet CS "
            strSql &= "Left Join GenMst Activity On Activity.pGenRowID = Isnull(CS.ComponentID,'') And Activity.numVal3=3 And Activity.GenID='045' "
            strSql &= "Left Join VPOMRPRef Ref on Ref.MRPCOstSheetID=CS.pRowID "
            strSql &= "Inner Join VPOHdr V_Hdr on V_Hdr.pRowID=Ref.VPOHdrID "
            strSql &= "Left Join POMRPHdr MRP on MRP.pRowID=CS.POMRPHdrID "
            strSql &= "Left Join POItemDtl PO_IDtl on PO_IDtl.pRowID=MRP.POItemDtlID "
            strSql &= "Left Join POItemHdr PO_IHdr on PO_IHdr.pRowID=PO_IDtl.POItemHdrID "
            strSql &= "Left Join POHdr PO_Hdr on PO_Hdr.pRowID=PO_IHdr.POID "
            strSql &= "Left Join ItemMst Item on Item.PRowID=PO_IDtl.ItemID "
            strSql &= "Left Join GenMst GMst On GMst.pGenRowID=Item.UnitID And GMst.GenID='050' "
            strSql &= "Left JOIN AssoHeader Co On Co.pRowID = PO_Hdr.CompanyID "
            strSql &= "Where V_Hdr.VPOTypeID='36' "

            IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~38~08")) > 0

            strSql &= "And MRP.Status='70' "
            If IsVPOApprovalEnabled Then
                strSql &= "And V_Hdr.Status='70' "
            Else
                strSql &= "And V_Hdr.Status='20' "
            End If


            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                strSql &= " And (PO_Hdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or PO_Hdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or Isnull(Activity.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') like '%" & Replace(Trim(strValue), "'", "''") & "%' "
                strSql &= " )"
            End If
            ' -- Quick Search ----------------------------------------


            ' == Advance Search Start=======================================================By Deepak(29 Nov 2014)
            'Company Start
            If Trim(arrParamString(23)) <> "" Then strSql &= " And PO_Hdr.CompanyID = '" & Trim(arrParamString(23)) & "' "
            'Company End
            'Period Start
            If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
                Select Case Val(arrParamString(24))
                    Case 1, 2
                        strValue = IIf(Val(arrParamString(24)) = 1, "ReciptDate", "recAddDt")
                        strSql &= " And PO_Hdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                           " And DateAdd(d, -1, PO_Hdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End Select
            End If
            'Period End

            'PO Status Start
            If Not arrParamString(26) Is Nothing Then
                Select Case Val(arrParamString(26))
                    Case 0, 20, 50, 65, 70
                        strValue = arrParamString(26)
                        strSql &= " And PO_Hdr.Status=" & strValue & " "
                End Select
            End If
            'PO Status Start


            'PONO Start
            If Trim(arrParamString(47)) <> "" Then
                strValue = Trim(arrParamString(47))
                strSql &= " And (PO_Hdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or PO_Hdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or PO_Hdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            'PONO End

            'Item No Start
            If Trim(arrParamString(52)) <> "" Then
                strValue = Trim(arrParamString(52))
                strSql &= " And (Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                         " ) "
            End If
            'Item No End

            'MRP No Start
            If Trim(arrParamString(57)) <> "" Then
                strValue = Trim(arrParamString(57))
                strSql &= " And (MRP.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or MRP.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " ) "
            End If
            'MRP No End

            'Production Activity Start
            If Trim(arrParamString(82)) <> "" Then
                strValue = Trim(arrParamString(82))
                strSql &= " And CS.ComponentID=" & strValue & " "
            End If
            'Production Activity End

            ' == Advance Search End=========================================================By Deepak(29 Nov 2014)

            strQry = " WITH ROW_TABLE_HDR AS (" & strSql & ") " & _
              "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE_HDR) As TotalRecords " & _
              "   FROM ROW_TABLE_HDR " & _
              "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
              "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
              "   ORDER BY RowNumber  "

            strQry &= "             " & Chr(253) & "                "
            strQry &= "WITH ROW_TABLE AS ( "
            strQry &= "Select "
            strQry &= "CS.pRowID As CS_RowID,CS.ComponentID As CS_ActivityID, "
            strQry &= "FBHdr.pRowID As HFB_RowID,FBHdr.FeedBackDate As HFB_FBDate,Isnull(FBHdr.AddOnInfo,'') As HFB_AddOn,FBInp.pRowID As IO_RowID,FBInp.Qty As IO_Qty,MRP_Inp.MaterialID As IO_MaterialID,MRP_Inp.numval1 As IO_Numval1, "
            strQry &= "Isnull(Mat.ItemDescr,'') As IO_ItemName,Isnull(GMst.MainDescr,'') As IO_CUnit,'I' As IO_Type "
            strQry &= "from VPOFeedBackInp FBInp "
            strQry &= "Inner Join POMRPInputMaterial MRP_Inp on MRP_Inp.pRowID=FBInp.MRPInputDataKeyID "
            strQry &= "Left Join vwMaterialMst Mat on Mat.pRowID=MRP_Inp.MaterialID "
            strQry &= "Left Join VPOFeedBackHdr FBHdr on FBHdr.pRowID=FBInp.VPOFeedBackHdrID "
            strQry &= "Inner Join POMRPCostSheet CS on CS.pRowID=FBHdr.MRPCostSheetID "
            strQry &= "Left Join GenMst GMst On GMst.pGenRowID=Mat.PurchUnitID And GMst.GenID='050' "
            strQry &= "Where MRP_Inp.numval1=0 "
            strQry &= " Union "
            strQry &= "Select "
            strQry &= "CS.pRowID As CS_RowID,CS.ComponentID As CS_ActivityID, "
            strQry &= "FBHdr.pRowID As HFB_RowID,FBHdr.FeedBackDate As HFB_FBDate,Isnull(FBHdr.AddOnInfo,'') As HFB_AddOn,FBInp.pRowID As IO_RowID,FBInp.Qty As IO_Qty,MRP_Inp.MaterialID As IO_MaterialID,MRP_Inp.numval1 As IO_Numval1, "
            strQry &= "Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As IO_ItemName,Isnull(GMst.MainDescr,'') As IO_CUnit,'I' As IO_Type "
            strQry &= "from VPOFeedBackInp FBInp "
            strQry &= "Inner Join POMRPInputMaterial MRP_Inp on MRP_Inp.pRowID=FBInp.MRPInputDataKeyID "
            strQry &= "Left Join ItemMst Mat on Mat.pRowID=MRP_Inp.MaterialID  "
            strQry &= "Left Join VPOFeedBackHdr FBHdr on FBHdr.pRowID=FBInp.VPOFeedBackHdrID "
            strQry &= "Inner Join POMRPCostSheet CS on CS.pRowID=FBHdr.MRPCostSheetID "
            strQry &= "Left Join GenMst GMst On GMst.pGenRowID=Mat.UnitID And GMst.GenID='050' "
            strQry &= "Where MRP_Inp.numval1=1 "


            strQry &= " Union "


            strQry &= "Select "
            strQry &= "CS.pRowID As CS_RowID,CS.ComponentID As CS_ActivityID, "
            strQry &= "FBHdr.pRowID As HFB_RowID,FBHdr.FeedBackDate As HFB_FBDate,Isnull(FBHdr.AddOnInfo,'') As HFB_AddOn,FBOut.pRowID As IO_RowID,FBOut.Qty As IO_Qty,MRP_Out.MaterialID As IO_MaterialID,1 As IO_Numval1, "
            strQry &= "Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As IO_ItemName,Isnull(GMst.MainDescr,'') As IO_CUnit,'O' As IO_Type "
            strQry &= "from VPOFeedBackOut FBOut  "
            strQry &= "Inner Join POMRPOutputMaterial MRP_Out on MRP_Out.pRowID=FBOut.MRPOutputDataKeyID "
            strQry &= "Left Join ItemMst Mat on Mat.pRowID=MRP_Out.MaterialID  "
            strQry &= "Left Join VPOFeedBackHdr FBHdr on FBHdr.pRowID=FBOut.VPOFeedBackHdrID "
            strQry &= "Inner Join POMRPCostSheet CS on CS.pRowID=FBHdr.MRPCostSheetID "
            strQry &= "Left Join GenMst GMst On GMst.pGenRowID=Mat.UnitID And GMst.GenID='050' "

            strQry &= " )"
            strQry &= " Select * from ROW_TABLE "





            DataSet_Master = CommonFxn.GetData(strQry)
            If IsNothing(DataSet_Master) Then Return False
            dt_hdr = DataSet_Master.Tables(0)
            dt_dtl = DataSet_Master.Tables(1)


            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If DataSet_Master.Tables.Count > 0 Then If DataSet_Master.Tables(0).Rows.Count > 0 Then intTotalPages = Val(DataSet_Master.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14

            Return True
        End Function
#End Region

#Region "Load HTML"
        Public Sub FillGridList()
            If IsNothing(dt_hdr) Then Exit Sub
            If dt_hdr.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            'Top Header Start
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='4'>PO Detail</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='4'>FeedBack Detail</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='4'>Input</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='4'>Output</td>")
            Response.Write("</tr>")
            Response.Write("<tr height='22px'>")
            Response.Write("<td nowrap align='center' width='1%' valign='middle' class='silver Bold XXSmall BorderRightWhite'>PO Status</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Company</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>PO Number</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Item No</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>MRP No</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Production Activity</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>FeedBack Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Feedback Descripation</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>S.No</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Material No</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite' colspan='2'>Qty</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>S.No</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Item No</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite' colspan='2'>Qty</td>")

            Response.Write("</tr>")
            Dim sCostSheetID, sFB_RowID, sAnchorLink, strValue, strValue2 As String
            Dim dr() As DataRow
            Dim Dt_FB As DataTable = dt_dtl.DefaultView.ToTable(True, "CS_RowID", "HFB_RowID", "HFB_FBDate", "HFB_AddOn")

            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val("900011") = 900012, "31", "21") & "~08")) > 0
            sCostSheetID = "" : sAnchorLink = ""

            For i = 0 To dt_hdr.Rows.Count - 1
                sCostSheetID = Trim(dt_hdr.Rows(i).Item("CS_RowID"))
                dr = Nothing
                dr = Dt_FB.Select("CS_RowID='" & sCostSheetID & "' ")
                Response.Write("<tr  height='22px'>")

                If blnView Then
                    sAnchorLink = "javascript:jsCallMasterForm(" & Chr(34) & "VPO_Feed" & Chr(34) & "," & Chr(34) & "302009000" & Chr(34) & "," & Chr(34) & 1 & Chr(34) & "," & Chr(34) & Trim(dt_hdr.Rows(i).Item("PO_ItemRowID")) & Chr(34) & "," & Chr(34) & Trim(dt_hdr.Rows(i).Item("CS_ActivityID")) & Chr(34) & "," & Chr(34) & Trim(dt_hdr.Rows(i).Item("CS_RowID")) & Chr(34) & "," & Chr(34) & Trim(dt_hdr.Rows(i).Item("VPO_RowID")) & Chr(34) & ")"
                End If



                'Status
                Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft BorderTopSilverBig XXSmall' colspan='1'>")
                strValue = FrontObject.PurchaseOrderStatus(Val(dt_hdr.Rows(i).Item("PO_Status")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                strValue2 = FrontObject.PurchaseOrderStatus(Val(dt_hdr.Rows(i).Item("PO_Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Response.Write("</td>")


                'Company
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilverBig XXSmall'>")
                Response.Write("<a class='questions' title='Add Feedback'  href='" & sAnchorLink & "' >" & Trim(dt_hdr.Rows(i).Item("Company")) & "</a>")
                Response.Write("&nbsp;</td>")

                'IIPONO
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilverBig XXSmall'>")
                Response.Write("<a class='questions' title='Add Feedback'  href='" & sAnchorLink & "' >" & Trim(dt_hdr.Rows(i).Item("PO_IIPONo")) & "</a>")
                Response.Write("&nbsp;</td>")

                'Item No
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilverBig XXSmall'>")
                Response.Write("<a class='questions' title='Add Feedback'  href='" & sAnchorLink & "'>" & Trim(dt_hdr.Rows(i).Item("PO_ItemNo")) & "</a>")
                Response.Write("&nbsp;</td>")

                'MRP No
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilverBig XXSmall'>")
                Response.Write("<a class='questions' title='Add Feedback'   href='" & sAnchorLink & "'>" & Replace(FrontObject.removeZeros(Trim(dt_hdr.Rows(i).Item("MRP_RowID")), 3), "'", "''") & "</a>")
                Response.Write("&nbsp;</td>")

                'PActivity
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilverBig XXSmall'>")
                Response.Write("<a class='questions' title='Add Feedback'  href='" & sAnchorLink & "'>" & Trim(dt_hdr.Rows(i).Item("CS_ActivityName")) & "</a>")
                Response.Write("&nbsp;</td>")

                If dr.Length > 0 Then
                    For fb = 0 To dr.Length - 1
                        sFB_RowID = ""
                        sFB_RowID = Trim(dr(fb).Item("HFB_RowID"))

                        If fb > 0 Then
                            Response.Write("</tr>")
                            Response.Write("<tr  height='22px'>")
                            Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft XXSmall' colspan='1'></td>")
                            Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft XXSmall' colspan='1'></td>")
                            Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft XXSmall' colspan='1'></td>")
                            Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft XXSmall' colspan='1'></td>")
                            Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft XXSmall' colspan='1'></td>")
                            Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft XXSmall' colspan='1'></td>")
                        End If

                        'FeedBack Date
                        Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft XXSmall " & IIf(fb = 0, "BorderTopSilverBig", "BorderTopSilver") & "'>")
                        Response.Write("<a class='questions' title='Add Feedback'  href='" & sAnchorLink & "'>" & CommonFxn.DateCheck.DateToString(dr(fb).Item("HFB_FBDate")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        'FeedBack Descripation
                        Response.Write("<td  style='word-wrap: break-word;' align='left' valign='top' class='BorderLeft XXSmall " & IIf(fb = 0, "BorderTopSilverBig", "BorderTopSilver") & "'>")
                        Response.Write("<a style='word-wrap: break-word;' class='questions XXSmall' title='Add Feedback'  href='" & sAnchorLink & "'>" & Trim(dr(fb).Item("HFB_AddOn")) & "</a>")
                        Response.Write("</td>")

                        InputOutput_Print(sFB_RowID, sCostSheetID, sAnchorLink, fb)
                    Next
                Else
                    'if Blank
                    For k = 0 To 9
                        Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft BorderTopSilverBig XXSmall' colspan='1'></td>")
                    Next
                    'if Blank
                End If

                'Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft BorderTopSilver XXSmall' colspan='8'></td>")
                Response.Write("</tr>")
            Next




            Response.Write("<tr><td align='center' colspan='16' valign='top' class='BorderBottomSilverBig'></td></tr>")
            Response.Write("</table>")
            'Top Header End
        End Sub

        Private Sub InputOutput_Print(ByVal sFB_RowID As String, ByVal sCS_RowID As String, ByVal sAnchorLink As String, ByVal ifb As String)
            Dim dr_Inp(), dr_Out() As DataRow
            Dim iMaxLoop, i_Inp, i_Out, iSeq As Integer
            iMaxLoop = 0 : i_Inp = 0 : i_Out = 0
            dr_Inp = Nothing : dr_Out = Nothing
            dr_Inp = dt_dtl.Select("HFB_RowID='" & sFB_RowID & "' And IO_Type='I' And CS_RowID='" & sCS_RowID & "' ")
            dr_Out = dt_dtl.Select("HFB_RowID='" & sFB_RowID & "' And IO_Type='O' And CS_RowID='" & sCS_RowID & "' ")
            If Not dr_Inp Is Nothing Then
                i_Inp = dr_Inp.Length
            End If
            If Not dr_Out Is Nothing Then
                i_Out = dr_Out.Length
            End If
            iMaxLoop = IIf(i_Inp > i_Out, i_Inp, i_Out)

            If iMaxLoop = 0 Then
                For i = 0 To 7
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft BorderTopSilver XXSmall' colspan='1'></td>")
                Next
                Exit Sub
            End If

            For K = 0 To iMaxLoop - 1
                iSeq = K + 1

                If K > 0 Then
                    Response.Write("</tr>")
                    Response.Write("<tr  height='22px'>")
                    For i = 0 To 7
                        Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft " & IIf(ifb = 0 And K = 0, "BorderTopSilverBig", "") & "' colspan='1'></td>")
                    Next
                End If

                If K < i_Inp And i_Inp > 0 Then
                    Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft XXSmall " & IIf(ifb = 0 And K = 0, "BorderTopSilverBig", "BorderTopSilver") & "'>")
                    Response.Write("<a class='questions' title='Add Feedback'  href='" & sAnchorLink & "'>" & Val(iSeq) & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td style='word-wrap: break-word' align='left' valign='top' class='BorderLeft XXSmall " & IIf(ifb = 0 And K = 0, "BorderTopSilverBig", "BorderTopSilver") & "'>")
                    Response.Write("<a class='questions' title='Add Feedback'  href='" & sAnchorLink & "'>" & Trim(dr_Inp(K).Item("IO_ItemName")) & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td style='word-wrap: break-word' align='right' valign='top' class='BorderLeft XXSmall " & IIf(ifb = 0 And K = 0, "BorderTopSilverBig", "BorderTopSilver") & "'>")
                    Response.Write("<a class='questions'  href='" & sAnchorLink & "'>" & Val(dr_Inp(K).Item("IO_Qty")) & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td style='word-wrap: break-word' align='left' valign='top' class='BorderLeft XXSmall " & IIf(ifb = 0 And K = 0, "BorderTopSilverBig", "BorderTopSilver") & "'>")
                    Response.Write("<a class='questions' title='Add Feedback'  href='" & sAnchorLink & "'>" & Trim(dr_Inp(K).Item("IO_CUnit")) & "</a>")
                    Response.Write("&nbsp;</td>")
                Else
                    For i = 0 To 3
                        Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft XXSmall " & IIf(ifb = 0 And K = 0, "BorderTopSilverBig", "") & "' colspan='1'></td>")
                    Next
                End If

                If K < i_Out And i_Out > 0 Then
                    Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft XXSmall " & IIf(ifb = 0 And K = 0, "BorderTopSilverBig", "BorderTopSilver") & "'>")
                    Response.Write("<a class='questions' title='Add Feedback'   href='" & sAnchorLink & "'>" & Val(iSeq) & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td style='word-wrap: break-word' align='left' valign='top' class='BorderLeft XXSmall " & IIf(ifb = 0 And K = 0, "BorderTopSilverBig", "BorderTopSilver") & "'>")
                    Response.Write("<a class='questions' title='Add Feedback'   href='" & sAnchorLink & "'>" & Trim(dr_Out(K).Item("IO_ItemName")) & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td style='word-wrap: break-word' align='right' valign='top' class='BorderLeft XXSmall " & IIf(ifb = 0 And K = 0, "BorderTopSilverBig", "BorderTopSilver") & "'>")
                    Response.Write("<a class='questions'  href='" & sAnchorLink & "'>" & Val(dr_Out(K).Item("IO_Qty")) & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td style='word-wrap: break-word' align='left' valign='top' class='BorderLeft XXSmall " & IIf(ifb = 0 And K = 0, "BorderTopSilverBig", "BorderTopSilver") & "'>")
                    Response.Write("<a class='questions' title='Add Feedback'   href='" & sAnchorLink & "'>" & Trim(dr_Out(K).Item("IO_CUnit")) & "</a>")
                    Response.Write("&nbsp;</td>")
                Else

                    For i = 0 To 3
                        Response.Write("<td nowrap align='center' valign='middle' class='BorderLeft XXSmall " & IIf(ifb = 0 And K = 0, "BorderTopSilverBig", "") & "' colspan='1'></td>")
                    Next

                End If

            Next



        End Sub
#End Region

        Private Sub btnRefresh_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnRefresh.ServerClick
            blnRefresh = True
        End Sub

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
            sbScript.Append(" InitJS('ProductionFeedback', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Window Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------


            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("   var objFrame =  GetObjectByID('ifrBody');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------


            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region
    End Class
End Namespace
