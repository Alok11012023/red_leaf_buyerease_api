Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class POMaterialAllocationNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DataSet As New DataSet
        Public dtHdr, dtDtl As New DataTable
        Public strOptionID, strRemoveStatus, sQuery, strSql, strCommunityID, strCaptionConfigPrefix, strAuditLog As String
        Public strDescrType, strParamString, strParamText, strVal, arrParamString() As String
        Public intOpenMode, intTotalPages, intSelectedPage, intPageSize, intLoadUserSelection, intDtFormat As Integer
        Public blnShowCommercialInfo, blnRefresh As Boolean

        Public blnAdd, blnView, blnEdit As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(POMaterialAllocationNav))
            CommonFxn = Session("CommonFxn")
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))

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
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("POMATALL", strParamText)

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

            'Set Caption Configuration
            strDescrType = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~41~01"))
            'Set Caption Configuration

            If Not Page.IsPostBack Then
                BtnSearchGo_ServerClick(sender, e)
            End If




            'Load Data ---------------------By Deepak
            If Not LoadData() Then Exit Sub
            'Load Data ---------------------By Deepak

            ErrorCode2Msg()

            strDescrType = IIf(strDescrType = "", "Material Allocation Against PO", strDescrType)

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            ' --------------------------------------------------------------
            BuildClientSideScript()
            BuildDocMenu()
            ' --------------------------------------------------------------
        End Sub
#End Region

#Region "Check Mode"
        Protected Sub CheckMode()
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")
        End Sub
        Private Sub BuildDocMenu()
            Dim c1MenuItem As New C1MenuItem
            mnuPOOptions.Items.Clear()
            If blnAdd Then
                c1MenuItem = FrontObject.CreateC1MenuItem(98, "Add New", "javascript:jsCallMasterForm(" & Chr(34) & "PO_MATAllocation" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ",0)")
                mnuPOOptions.Items.Add(c1MenuItem) : mnuPOOptions.Items(mnuPOOptions.Items.Count - 1).DisplayVisible = blnAdd
                mnuPOOptions.Items.Add(c1MenuItem)
            End If
        End Sub
#End Region

#Region "Load Data"
        Public Function LoadData() As Boolean
            Dim strValue As String = ""
            sQuery = "Select ROW_NUMBER() OVER(Order By Hdr.pRowID)  AS RowNumber,Hdr.*, "
            sQuery &= "Isnull(POHdr.IIPONo,'') as IIPONo,BuyerPODt,ReciptDate,"
            sQuery &= "Isnull(Co.DisplayName,'') As CompanyName,POHdr.Status As POStatus,"
            sQuery &= "Isnull(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo,"
            sQuery &= "ISNULL(POHdr.CustomerID,'') As CustomerID, ISNULL(c.DisplayName,'') As Customer, ISNULL(Dept.MainDescr,'') as Department,ISNULL(POHdr.VendorID,'') As VendorID,ISNULL(v.DisplayName,'') As Vendor,"
            sQuery &= " ISNULL(POHdr.BuyerID,'') As BuyerID,ISNULL(b.DisplayName,'') As Buyer,ISNULL(Team.TeamDescr,'') as Team, ISNULL(POHdr.MRTeam,'') As MRTeam,ISNULL(umMR.UserName,'') as MR, "
            sQuery &= "ISNULL(POHdr.LRID,'') As LRID, ISNULL(umLR.UserName,'') as LR,"
            If CommonFxn.User.ContactType > 0 Then          ' Customer / Vendor
                sQuery &= " 1 As TeamMode "
            Else
                sQuery &= " ISNULL((Select Count(*) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' Or UserTeams.SubTeamID = POHdr.LRID) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),0) As TeamMode "
            End If
            sQuery &= " from POMaterialAllocationHdr hdr"
            sQuery &= " INNER Join PoHdr on PoHdr.pRowID=Hdr.POHdrID "
            sQuery &= " Left JOIN AssoHeader c on c.pRowID = POHdr.CustomerID"
            sQuery &= " Left JOIN AssoHeader v on v.pRowID = POHdr.VendorID"
            sQuery &= " Left JOIN AssoHeader b on b.pRowID = POHdr.BuyerID"
            sQuery &= " Left JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID"
            sQuery &= " LEFT JOIN AssoDepartment BuyDept On BuyDept.AssoMainID = c.AssociateTypeID And BuyDept.AssoID = c.pRowID And BuyDept.pRowID = POHdr.DeptID "
            sQuery &= " LEFT JOIN GenMst Dept On Dept.pGenRowID = BuyDept.DeptID"
            sQuery &= " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID"
            sQuery &= " LEFT JOIN SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam"
            sQuery &= " LEFT JOIN SubTeamHeader umLR on umLR.pRowID = POHdr.LRID"
            sQuery &= " Where hdr.recEnable=1  "

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                sQuery &= " And (hdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                  " Or hdr.IIAllocationNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                  " Or PoHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                  " Or PoHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                  " Or ISNULL(c.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                  " Or PoHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                  " ) "
            End If
            ' -- Quick Search ----------------------------------------

            'Company Search
            If Trim(arrParamString(23)) <> "" Then strSql &= " And POHdr.CompanyID = '" & Trim(arrParamString(23)) & "' "

            'Period Start
            If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
                Select Case Val(arrParamString(24))
                    Case 1, 2, 99, 98
                        strValue = IIf(Val(arrParamString(24)) = 1, "hdr.AllocationDate", IIf(Val(arrParamString(24)) = 2, "POHdr.ReciptDate", IIf(Val(arrParamString(24)) = 98, "hdr.recDt", "hdr.recAddDt")))
                        sQuery &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                           " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End Select
            End If
            'Period End


            'Status Start
            If Not arrParamString(25) Is Nothing Then
                Select Case Val(arrParamString(25))
                    Case 0, 20, 18, 50, 65, 70, 80, 85
                        strValue = arrParamString(25)
                        sQuery &= " And hdr.Status='" & strValue & "' "
                End Select
            End If

            'Status End

            'Allocation No Search
            If Trim(arrParamString(47)) <> "" Then
                strValue = Trim(arrParamString(47))
                sQuery &= " And (hdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or hdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or hdr.IIAllocationNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            'Allocation No Search


            'Search
            If Trim(arrParamString(81)) <> "" Then 'Customer

            End If
            If Trim(arrParamString(82)) <> "" Then 'Vendor

            End If

            If Trim(arrParamString(83)) <> "" Then 'Department

            End If
            'Search

            'Paging Area Start==By Deepak
            sQuery = " WITH ROW_TABLE AS (" & sQuery & ") " & _
               "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
               "   FROM ROW_TABLE " & _
               "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
               "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
               "   ORDER BY RowNumber  "
            'Paging Area End==By Deepak

           


            sQuery &= "          " & Chr(253) & "            "

            sQuery &= "Select "
            sQuery &= " ADtl.pRowID As RowID,ADtl.MaterialID,Isnull(ADtl.MatReqQty,0) As MatReqQty,ADtl.POMRPID,Isnull(ADtl.POMRPCSID,'') As POMRPCSID,Isnull(ADtl.MatAllocateQty,0) As MatAllocateQty,ADtl.POMatAllocationHdrID, "
            sQuery &= " "
            sQuery &= " Dtl.pRowID As D_RowID,Dtl.ItemID As D_ItemID,Dtl.OrderQty As D_OrderQty,Isnull(ADtl.MatStatus,0) As MatStatus, "
            sQuery &= " Mst.ItemTypeID As Mat_TypeID,Isnull(Mst.ItemNo,'') As Mat_No,Isnull(Mst.ItemDescr,'') As Mat_Descr, "
            sQuery &= " Isnull(Left(Itm.ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))),'') As I_ItemNo,Isnull(LTRIM(RTRIM(Itm.ItemDescr)),'') As I_ItemDescr "
            sQuery &= ""
            sQuery &= "from POMaterialAllocationDtl ADtl "
            sQuery &= " Inner Join ItemMst Itm On Itm.pRowID = ADtl.ItemID"
            sQuery &= " Inner Join POItemDtl Dtl on Dtl.pRowID=ADtl.POItemDtlID"
            sQuery &= " Left Join vWMaterialMst Mst On Mst.pRowID=ADtl.MaterialID"
            sQuery &= " Where ADtl.POMatAllocationHdrID<>'' And ADtl.RecEnable=1 "

            'Allocation No Search
            If Trim(arrParamString(52)) <> "" Then
                strValue = Trim(arrParamString(52))
                sQuery &= " And (Isnull(Left(Itm.ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))),'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or Itm.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or Isnull(LTRIM(RTRIM(Itm.ItemDescr)),'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            'Allocation No Search
            DataSet = CommonFxn.GetData(sQuery)
            If DataSet.Tables.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            dtDtl = DataSet.Tables(1)
            CheckMode()

            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If DataSet.Tables.Count > 0 Then If DataSet.Tables(0).Rows.Count > 0 Then intTotalPages = Val(DataSet.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14

            Return True
        End Function
#End Region

#Region "Display HTML"
        Public Sub FillGridList()
            Dim strValue, strValue2, strAnchor, sRowID, strToolTip, strItemBody, strIIPONo As String
            If IsNothing(dtHdr) Then Exit Sub
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            'Header Part Start
            Response.Write("<tr height='22'>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='3'>Allocation Detail</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='3'>PO Detail</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='3'>Item Detail</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='5'>Material Detail</td>")
            Response.Write("</tr>")

            Response.Write("<tr height='22'>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Allocation Status&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Allocation No.&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Allocation Date&nbsp;</td>")

            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Buyer PO No.&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;PO Temp No&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;PO Date&nbsp;</td>")



            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Particular&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Order Qty&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;MRP No&nbsp;</td>")

            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;S.No</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Material</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Req Qty</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Allocated Qty</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Status</td>")
            Response.Write("</tr>")
            'Header Part End
            strAnchor = ""
            For iRow = 0 To dtHdr.Rows.Count - 1
                sRowID = Trim(dtHdr.Rows(iRow).Item("pRowID"))
                strAnchor = "javascript:jsCallMasterForm(" & Chr(34) & "PO_MATAllocation" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ",1," & Chr(34) & sRowID & Chr(34) & ");"
                Response.Write("<tr  height='22'>")
                strValue = FrontObject.CommonStatus(Val(dtHdr.Rows(iRow).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                strValue2 = FrontObject.CommonStatus(Val(dtHdr.Rows(iRow).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                Response.Write("<td nowrap  align='center' valign='top' class='BorderLeftSilver BorderTopSilver XXSmall'>")
                Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Response.Write("</td>")


                ' ------ Build Tooltip Text --------------------------------------------------
                strIIPONo = IIf(Trim(dtHdr.Rows(iRow).Item("IIPONo")) <> "", Trim(dtHdr.Rows(iRow).Item("IIPONo")), FrontObject.removeZeros(Trim(dtHdr.Rows(iRow).Item("POHdrID")), 3))
                strItemBody = "PO ID - " & FrontObject.removeZeros(dtHdr.Rows(iRow).Item("POHdrID"), 3) & "<br />"
                strToolTip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strToolTip = " title='header=[" & Replace(Trim(strIIPONo), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtHdr.Rows(iRow).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If

                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtHdr.Rows(iRow).Item("IIAllocationNo")) & "</a>")
                Response.Write("&nbsp;</td>")


                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(iRow).Item("AllocationDate")) & "</a>")
                Response.Write("&nbsp;</td>")

                'Po Detail
                Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtHdr.Rows(iRow).Item("BuyerPONo")) & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtHdr.Rows(iRow).Item("IIPONo")) & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(iRow).Item("ReciptDate")) & "</a>")
                Response.Write("&nbsp;</td>")


                'Po Detail
                DisplayDetail(Trim(dtHdr.Rows(iRow).Item("pRowID")), iRow, strAnchor, Val(dtHdr.Rows(iRow).Item("Status")))
                'Po Detail


                Response.Write("</tr>")
            Next
            Response.Write("<tr><td align='center' colspan='14' valign='top' class='BorderBottomSilver'></td></tr>")
            Response.Write("</table>")
        End Sub

        Private Sub DisplayDetail(ByVal sPOMatAllHdrID As String, ByVal iRowNo As Integer, ByVal sAnchorString As String, ByVal iStatus As Integer)
            Dim dr() As DataRow
            Dim blnItemSet, blnItem As Boolean
            Dim sPOMRPID, sItemID As String
            sPOMRPID = "" : sItemID = ""
            Dim iCount, iMatStatus As Integer
            dr = dtDtl.Select("POMatAllocationHdrID='" & sPOMatAllHdrID & "' " & If(iStatus = 70 Or iStatus = 80 Or iStatus = 85, "And MatStatus>0", "") & " ")

            If dr.Length < 1 Then
                For B = 0 To 7
                    Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>&nbsp;</td>")
                Next
            End If


            For R = 0 To dr.Length - 1
                If sPOMRPID <> Trim(dr(R).Item("POMRPID")) Then
                    blnItemSet = True
                Else
                    blnItemSet = False
                End If

                If sItemID <> Trim(dr(R).Item("D_ItemID")) Or sPOMRPID <> Trim(dr(R).Item("POMRPID")) Then blnItem = True Else blnItem = False
                If blnItem Then iCount = 1 Else iCount += 1



                sPOMRPID = Trim(dr(R).Item("POMRPID"))
                sItemID = Trim(dr(R).Item("D_ItemID"))

                If R > 0 Then
                    Response.Write("</tr>")
                    Response.Write("<tr  height='22'>")

                    For B = 0 To 5
                        Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft XXSmall'>&nbsp;</td>")
                    Next

                End If

                'Item Detail


                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & IIf(blnItem, Trim(dr(R).Item("I_ItemNo")), "") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & IIf(blnItem, Val(dr(R).Item("D_OrderQty")), "") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & IIf(blnItemSet, Trim(dr(R).Item("POMRPID")), "") & "</a>")
                Response.Write("&nbsp;</td>")
                'Item Detail

                'Material Detail
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & Val(iCount) & ".</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td style='word-wrap: break-word' align='left' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & Trim(dr(R).Item("Mat_Descr")) & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & Val(dr(R).Item("MatReqQty")) & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & Val(dr(R).Item("MatAllocateQty")) & "</a>")
                Response.Write("&nbsp;</td>")
                iMatStatus = Val(dr(R).Item("MatStatus"))
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<span class='ErrorMessage'  href='" & sAnchorString & "'>" & IIf(iMatStatus = 1, "Allocated", IIf(iMatStatus = 2, "Released", IIf(iMatStatus = 3, "Deallocated", IIf(iStatus = 70 Or iStatus = 80 Or iStatus = 85, "Not Allocate", "Pending")))) & "</span>")
                Response.Write("&nbsp;</td>")
                'Material Detail

            Next



        End Sub
#End Region

#Region "Button Event"
        Private Sub btnRefresh_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnRefresh.ServerClick
            blnRefresh = True
        End Sub

        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick

        End Sub
#End Region

#Region "Common Function"
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            'lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            'lblErrorMsg.Text = Trim(str0ErrCode)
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
            sbScript.Append(" InitJS('POMaterialAllocationNav', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
