Namespace BuyerEaseBH
    Partial Class EFiling
        Inherits System.Web.UI.Page
        Protected CommonFxn As CommonLayer.Common
        Protected FrontObject As BuyerEaseBH.FrontCommon
        Private POFxn As POClass
        Protected dtPO, dtItem, dtCols As DataTable
        Protected intPageSize, intSelectedPage, intTotalPages, IntDtFormat, OpenMode, PO_ColSpan As Integer
        Protected strQry, sValue, strOptionID, strParamString, strParamText, arrParamString(), strJoins As String
        Protected blnShowCommercialInfo, blnLoadUserSelection As Boolean
        Protected ds, dsTemp As DataSet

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

#Region " Form Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            ' ----- Initialize Form Variables ----------------------------------
            Ajax.Utility.RegisterTypeForAjax(GetType(EFiling))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            OpenMode = Val(Request("OpenMode"))
            strParamString = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strParamText = FrontObject.FixURL(Trim(Request("ParamText")))
            If Not Page.IsPostBack Then txtSearch.Value = FrontObject.FixURL(Trim(Request("QuickSearchValue")))
            blnLoadUserSelection = OpenMode > 0 AndAlso Val(Request("LoadUserSelection")) > 0

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            ' ------------------------------------------------------------------
            IntDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' -- Advance Search String -----------------------------------------
            If blnLoadUserSelection Then strParamString = FrontObject.LoadUserSelection("EFiling", strParamText)
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))

            If intPageSize < 1 Then intPageSize = 600

            If OpenMode > 0 Then
                intPageSize = 20000     ' for Download only, all records should be downloaded in excel, it is assumed that record will be less than 20,000
            End If
            ' ------------------------------------------------------------------

            If Not IsPostBack Then
                intSelectedPage = 0
                FillData()
            End If
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick, btnRefresh1.ServerClick, btnPageReload.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
            FillData()
        End Sub
#End Region

#Region " Load Data "
        Private Sub FillData()
            Dim strSql, strSql1, strValue, sWhere As String
            sWhere = GetWhereQuery()

            strSql = "" : strSql1 = ""

            ' Load Enclosures
            strSql1 = "" & _
                " Select t.EnclCount, t.ContextType, t.EncType, t.EncUpDt, t.ContextID, t.POItemHdrID, t.POID, t.FileIcon, t.ImagePathID, t.ImageName, t.IsImportant, t.EnclID, " & _
                " t.IsRead " & _
                " From " & _
                " ( " & _
                "       Select Row_Number() Over(partition by POHdr.pRowID, en.ContextType, en.EnclType Order by en.recAddDt desc) As RowNumber, " & _
                "       0 As EnclCount, en.ContextType As ContextType, en.EnclType As EncType, en.recAddDt As EncUpDt, en.ContextID, " & _
                "       '' As POItemHdrID, POHdr.pRowID As POID, en.pRowID As EnclID, ISNULL(en.IsRead,0) As IsRead, " & _
                "       ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(en.ImageExtn)),'') As FileIcon, " & _
                "       ISNULL(en.ImagePathID,'') As ImagePathID, ISNULL(en.ImageName,'') As ImageName, ISNULL(en.IsImportant,0) As IsImportant " & _
                "       From Enclosures en " & _
                "       Inner Join POHdr On POHdr.pRowID = en.ContextID " & _
                "       Inner Join POItemHdr On POItemHdr.POID = POHdr.pRowID " & _
                "       " & strJoins & _
                "       Where en.ContextType = '51' " & sWhere & _
                "       Group By POHdr.pRowID, en.ContextType , en.EnclType, en.recAddDt, en.ContextID, Upper(en.ImageExtn),ISNULL(en.ImagePathID,''),ISNULL(en.ImageName,''),ISNULL(en.IsImportant,0),en.pRowID,ISNULL(en.IsRead,0)" & _
                " )t " & _
                " Where t.RowNumber < 4 "   'Load only top 3 Enclosures

            strSql1 &= " UNION " & _
                " Select Count(*) As EnclCount, en.ContextType As ContextType, en.EnclType As EncType, '' As EncUpDt, '' As ContextID, " & _
                " '' As POItemHdrID, POHdr.pRowID As POID, " & _
                " '' As FileIcon, '' As ImagePathID, '' As ImageName, 0 As IsImportant, '' As EnclID, 0 As IsRead " & _
                " From Enclosures en " & _
                " Inner Join ItemMst itm On itm.pRowID = en.ContextID" & _
                " Inner Join POItemHdr On POItemHdr.ItemID = itm.pRowID " & _
                " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " " & strJoins & _
                " Where en.ContextType = '11' " & _
                " " & sWhere & _
                " Group By en.ContextType, en.EnclType, POHdr.pRowID "
            strSql1 &= " UNION " & _
                " Select Count(*) As EnclCount, '10' As ContextType, en.EnclType As EncType, '' As EncUpDt, '' As ContextID, " & _
                " '' As POItemHdrID, POHdr.pRowID As POID, " & _
                " '' As FileIcon, '' As ImagePathID, '' As ImageName, 0 As IsImportant, '' As EnclID, 0 As IsRead " & _
                " From Enclosures en " & _
                " Inner Join POTnA On POTnA.pRowID = en.ContextID " & _
                " Inner Join POItemDtl dtl on dtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr POItemHdr On POItemHdr.pRowID = dtl.POItemHdrID " & _
                " Inner Join POHdr POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " " & strJoins & _
                " Where en.ContextType = '41' " & _
                " " & sWhere & _
                " Group By en.EnclType, POHdr.pRowID "
            strSql1 &= " Order by ContextType Desc, EncType "

            ' Load PO Details
            strSql &= "Select ROW_NUMBER() OVER(ORDER BY t.BuyerPODt DESC, t.POID) AS RowNumber,* From " & _
                "(" & _
                " Select Distinct POHdr.pRowID As POID, POHdr.BuyerPODt, POHdr.BuyerPONo, umMR.UserName As MR, cust.Name As Customer, POHdr.CustomerID, " & _
                " Ven.Name As Vendor, " & _
                " ItemCount = ISNULL((Select Count(*) From POItemHdr WHere POID = POHdr.pRowID),0) " & _
                " From POHdr " & _
                " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join AssoHeader cust On cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " Left Join ItemMst I2 on I2.pRowID = POItemDtl.ItemID " & _
                " Left Join ItemMst I1 on I1.pRowID = POItemHdr.ItemID " & _
                " Where 1 = 1 "


            ' ==============================================================================================
            ' -- Associate Login -------------------------------------
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            ' --------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Action (Enclosure Not Uploaded) ---------------------
            If Not String.IsNullOrEmpty(arrParamString(23)) AndAlso Not Trim(arrParamString(23)) = "0" Then
                Dim arr = Split(arrParamString(23), "^")
                If arr(1) = "65" Then   'Item
                    strSql &= " And Not Exists(Select * From Enclosures e Where e.ContextID = POItemDtl.ItemID and e.ContextType = '11' And e.EnclType = " & arr(2) & " )"
                Else                    'PO
                    strSql &= " And Not Exists(Select * From Enclosures e Where e.ContextID = POHdr.pRowID and e.ContextType = '51' And e.EnclType = " & arr(2) & " )"
                End If
            End If

            ' -- PO Types --------------------------------------------
            If Val(arrParamString(22)) > 0 Then
                If Val(arrParamString(22)) < 20 Then
                    strSql &= " And Convert(int, POHdr.POType) < 20 "
                Else
                    strSql &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
                End If
            End If
            strValue = ""
            If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("SOTypes"))
            If Trim(strValue) <> "" And Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= ", "
            If Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("POTypes"))
            If Trim(strValue) <> "" Then strSql &= " And Convert(int, POHdr.POType) in (" & Trim(strValue) & ") "
            ' -- End - PO Types --------------------------------------

            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                    strSql &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                Case 6, 7                   ' 6 - TnA Start Date; 7 - TnA End Date
                    strValue = IIf(Val(arrParamString(7)) = 14, "EndDt", "StartDt")
                    strSql &= " And POItemDtl." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                Case 11, 12, 13, 14, 15, 17, 18, 19
                    If Val(arrParamString(24)) = 19 Then        ' 19 - Ship Date
                        strValue = "POItemHdr.ShipDt"
                    ElseIf Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        If blnShowCommercialInfo Then
                            strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                        Else
                            strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                        End If
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        If blnShowCommercialInfo Then
                            strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                        Else
                            strValue = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                        End If
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "POItemHdr.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "POItemHdr.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "POItemHdr.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "POItemHdr.DeliveryDt"
                    End If
                    strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                    'Case 21, 22                   ' 21 - Activity Target Date; 22 - Activity Completion Date
                    '    strValue = IIf(Val(arrParamString(24)) = 22, "ActualDt", "EstimatedDt")
                    '    strSql &= " And POTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                    '        "       And DateAdd(d, -1, POTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                Case 67                       ' 67-Latest Delivery Date
                    strSql &= " And ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "
                Case 16                     ' 16 - Shipment Planned for
                    strSql &= " And POItemHdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                        "   Where vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                        "       And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " " & _
                        "   ) "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strSql &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(27))
                Case 0                  ' 0 - Open
                    'strSql &= " And ( POHdr.Status in ('00','20') And ISNULL(POItemHdr.Status,0) in (0,20) ) "
                    strSql &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "

                Case 20                 'Hold
                    strSql &= " And ( (Convert(int,POHdr.Status) = 20 And ISNULL(POItemHdr.Status,0) in (0,20) ) Or (Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
                    ' strSql &= " And ((Convert(int,POHdr.Status) in (0,20,70)  or Convert(int,POItemHdr.Status) = 20))  "

                Case 50                  ' 50 - Cancelled
                    strSql &= " And ((Convert(int,POHdr.Status) = 50 And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "

                Case 65                  ' 65 - Closed
                    strSql &= " And ( (Convert(int,POHdr.Status) = 65 And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(28)) <> "" Then
                strSql &= " And POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' "
            End If
            ' -- End - PO Level --------------------------------------


            ' -- Color Code ------------------------------------------
            If Val(arrParamString(29)) > 0 Then
                strSql &= " And POHdr.ColorID = " & (Val(arrParamString(29)) - 1) & " "
            End If
            ' -- End - Color Code ------------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" OrElse Trim(txtSearch.Value) <> "" Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            "   ) "

                    Case 12             ' 12 - Customer
                        strSql &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 13             ' 13 - Vendor
                        strSql &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                        'Case 14             ' 14 - Team
                        '    strSql &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        "   ) "

                    Case 21             ' 21 - Item
                        strSql &= " And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case Else           ' ALL
                        strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " " & _
                            " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " " & _
                            " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " " & _
                            " Or POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " " & _
                            " Or POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
            'strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            '    " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

            ' Vendor; Vendor Contact; Vendor Country
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
            'strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            '    " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

            ' Product
            strSql &= FrontObject.GetMultiSelectionHelp("I2.ProdID", Trim(arrParamString(89)))

            ' Team; MR; QR; LR; QPA
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(90)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(91)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(92)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(93)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(94)))

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(95)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(96)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(97)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(98)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(99)))

            ' Ship Via, ActivityID
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", Trim(arrParamString(100)))
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(101)))
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(102)))
            'strSql &= FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", Trim(arrParamString(103)))
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================


            ''Order By
            'strSql &= " Order By BuyerPODt Desc "


            strSql = strSql1 & _
                "             " & Chr(253) & "            " & _
                " ;WITH ROW_TABLE AS (" & strSql & ")t ) " & _
                "   SELECT *, (SELECT Max(RowNumber) FROM ROW_TABLE) As TotalRecords " & _
                "   FROM ROW_TABLE " & _
                "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
                "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
                "   ORDER BY RowNumber "

            strSql &= "     " & Chr(253) & "    "

            ' Load Enclosure Heading
            strSql &= "" & _
            " Select Case MainID When '41' Then '10' Else MainID End As ContextType, SubID As EncType, SubDescr As EncTypeDescr " & _
            " From sysData22 " & _
            " Where GenID = '11' And MainID in ('11','41','51') " & _
            " Order by ContextType desc, EncType "

            ' --- Load Data ------------------------------------------
            ds = CommonFxn.GetData(strSql)
            dtPO = ds.Tables(1)
            dtItem = ds.Tables(0)
            dtCols = ds.Tables(2)
            ' --------------------------------------------------------

            '' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If ds.Tables(1).Rows.Count > 0 Then intTotalPages = Val(ds.Tables(1).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))

        End Sub

        Private Function GetWhereQuery() As String
            Dim strSql, strValue As String
            strSql = ""
            strJoins = ""

            ' -- Associate Login -------------------------------------
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            ' --------------------------------------------------------
            ' == Advance Search ============================================================================
            ' -- PO Types --------------------------------------------
            If Val(arrParamString(22)) > 0 Then
                If Val(arrParamString(22)) < 20 Then
                    strSql &= " And Convert(int, POHdr.POType) < 20 "
                Else
                    strSql &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
                End If
            End If
            strValue = ""
            If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("SOTypes"))
            If Trim(strValue) <> "" And Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= ", "
            If Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("POTypes"))
            If Trim(strValue) <> "" Then strSql &= " And Convert(int, POHdr.POType) in (" & Trim(strValue) & ") "
            ' -- End - PO Types --------------------------------------

            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                    strSql &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                Case 6, 7                   ' 6 - TnA Start Date; 7 - TnA End Date
                    strValue = IIf(Val(arrParamString(7)) = 14, "EndDt", "StartDt")
                    strSql &= " And POItemDtl." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                Case 11, 12, 13, 14, 15, 17, 18, 19
                    If Val(arrParamString(24)) = 19 Then        ' 19 - Ship Date
                        strValue = "POItemHdr.ShipDt"
                    ElseIf Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        If blnShowCommercialInfo Then
                            strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                        Else
                            strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                        End If
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        If blnShowCommercialInfo Then
                            strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                        Else
                            strValue = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                        End If
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "POItemHdr.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "POItemHdr.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "POItemHdr.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "POItemHdr.DeliveryDt"
                    End If
                    strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                    'Case 21, 22                   ' 21 - Activity Target Date; 22 - Activity Completion Date
                    '    strValue = IIf(Val(arrParamString(24)) = 22, "ActualDt", "EstimatedDt")
                    '    strSql &= " And POTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                    '        "       And DateAdd(d, -1, POTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                Case 67                       ' 67-Latest Delivery Date
                    strSql &= " And ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "
                Case 16                     ' 16 - Shipment Planned for
                    strSql &= " And POItemHdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                        "   Where vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                        "       And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " " & _
                        "   ) "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strSql &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(27))
                Case 0                  ' 0 - Open
                    'strSql &= " And ( POHdr.Status in ('00','20') And ISNULL(POItemHdr.Status,0) in (0,20) ) "
                    strSql &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "

                Case 20                 'Hold
                    strSql &= " And ( (Convert(int,POHdr.Status) = 20 And ISNULL(POItemHdr.Status,0) in (0,20) ) Or (Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
                    ' strSql &= " And ((Convert(int,POHdr.Status) in (0,20,70)  or Convert(int,POItemHdr.Status) = 20))  "

                Case 50                  ' 50 - Cancelled
                    strSql &= " And ((Convert(int,POHdr.Status) = 50 And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "

                Case 65                  ' 65 - Closed
                    strSql &= " And ( (Convert(int,POHdr.Status) = 65 And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(28)) <> "" Then
                strSql &= " And POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' "
            End If
            ' -- End - PO Level --------------------------------------


            ' -- Color Code ------------------------------------------
            If Val(arrParamString(29)) > 0 Then
                strSql &= " And POHdr.ColorID = " & (Val(arrParamString(29)) - 1) & " "
            End If
            ' -- End - Color Code ------------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" OrElse Trim(txtSearch.Value) <> "" Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            "   ) "

                    Case 12             ' 12 - Customer
                        strSql &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " /*Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'*/ " & _
                            " Or ISNULL(gdDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                        strJoins &= " Inner Join AssoHeader cust On cust.pRowID = POHdr.CustomerID " & _
                            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
                            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID "

                    Case 13             ' 13 - Vendor
                        strSql &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " /*Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'*/ " & _
                            "   ) "
                        strJoins &= " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID "

                        'Case 14             ' 14 - Team
                        '    strSql &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        '        "   ) "

                    Case 21             ' 21 - Item
                        strSql &= " And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " " & _
                            " ) "

                    Case Else           ' ALL
                        strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " " & _
                            " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " " & _
                            " Or POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " " & _
                            " Or POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                        strJoins &= " Inner Join AssoHeader cust On cust.pRowID = POHdr.CustomerID " & _
                            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
                            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
                            " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID "
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
            'strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            '    " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

            ' Vendor; Vendor Contact; Vendor Country
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
            'strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            '    " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

            '' Product
            'strSql &= FrontObject.GetMultiSelectionHelp("I2.ProdID", Trim(arrParamString(89)))

            ' Team; MR; QR; LR; QPA
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(90)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(91)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(92)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(93)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(94)))

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(95)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(96)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(97)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(98)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(99)))

            ' Ship Via, ActivityID
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", Trim(arrParamString(100)))
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(101)))
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(102)))
            'strSql &= FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", Trim(arrParamString(103)))

            Return strSql
        End Function

        <System.Web.Script.Services.ScriptMethod()> _
        <System.Web.Services.WebMethod()> _
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Shared Function LoadSKUDetails(ByVal POID As String, ByVal rowIndex As String) As String
            Dim strSql, sVal2, sLink As String
            Dim dsTemp As DataSet
            Dim dtEncl, dtItem, dtCols As DataTable
            Dim dr() As DataRow

            Dim sb As StringBuilder = New StringBuilder
            Dim CommonFxn As CommonLayer.Common = HttpContext.Current.Session("CommonFxn")
            Dim FrontObject As BuyerEaseBH.FrontCommon = New FrontCommon(CommonFxn)

            strSql = "Select POIH.pRowID, POIH.CustomerItemRef + ' (' + itm.ItemDescr + ')' As CustomerItemRef, POIH.POID, dtl.ItemID, itm.ItemNo, dtl.pRowID As POItemDtlID, " & _
                " TestValidUpto = ISNULL((Select Max(ValidUpto) From POTnATesting TR1 " & _
                "                           Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                "                           Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA1.ActivityID And ISNULL(gdActivity.numVal3,0) = 1 And ISNULL(gdActivity.pGenRowID,'') = ISNULL(gdActivity.chrVal3,'')" & _
                "                           Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "                           Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "                           Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "                           Where PO1.CustomerID = POHdr.CustomerID " & _
                "                           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                "                               And TR1.TestStatus <> 1 And Dtl1.ItemID = dtl.ItemID) " & _
                "                       , Convert(datetime,null) ), " & _
                " DeliveryDt = ISNULL(POIH.ExtendedDt,ISNULL(POIH.DeliveryDt,ISNULL(POIH.ConfirmDelDt,dtl.EndDt)))," & _
                " POTnARowID = ISNULL((Select Top 1 POTnA.pRowID From POTnA " & _
                "                       Inner Join GenMst gdActivity On gdActivity.pGenRowID = POTnA.ActivityID And ISNULL(gdActivity.numVal3,0) = 1 And ISNULL(gdActivity.pGenRowID,'') = ISNULL(gdActivity.chrVal3,'')" & _
                "                       Inner Join POItemDtl dtl2 ON dtl2.pRowID = POTnA.POItemDtlRowID And dtl2.ItemID = dtl.ItemID" & _
                "                       Inner Join POItemHdr Hdr2 on Hdr2.pRowID = dtl2.PoItemHdrID " & _
                "                       Inner Join POHdr PO2 on PO2.pRowID = Hdr2.POID And PO2.CustomerID = POHdr.CustomerID" & _
                "                       Where 1=1 " & _
                "                           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO2.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                "                       And POTnA.recEnable = 1 Order by POTnA.EstimatedDt desc),'')," & _
                " ISNULL(itm.HologramNo,'') As HologramNo, itm.pRowID As ItemID " & _
                " From POItemHdr POIH " & _
                " Inner Join POHdr On POHdr.pRowID = POIH.POID " & _
                " Inner Join POItemDtl dtl On dtl.POItemHdrID = POIH.pRowID " & _
                " Left Join ItemMst itm On itm.pRowID = dtl.ItemID " & _
                " Where POIH.POID = '" & POID & "'"

            strSql &= "             " & Chr(253) & "            "
            strSql &= "" & _
                " Select en.ContextType As ContextType, en.EnclType As EncType, en.recAddDt As EncUpDt, en.ContextID, ISNULL(en.IsRead,0) As IsRead, " & _
                " POIH.pRowID As POItemHdrID, POHdr.pRowID As POID, en.pRowID As EnclID, ISNULL(en.IsImportant,0) As IsImportant," & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(en.ImageExtn)),'') As FileIcon, " & _
                " ISNULL(en.ImagePathID,'') As ImagePathID, ISNULL(en.ImageName,'') As ImageName, POItemDtl.pRowID As POItemDtlID " & _
                " From Enclosures en " & _
                " Inner Join ItemMst itm On itm.pRowID = en.ContextID " & _
                " Inner Join POItemDtl On POItemDtl.ItemID = itm.pRowID " & _
                " Inner Join POItemHdr POIH On POIH.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr On POHdr.pRowID = POIH.POID " & _
                " Where POHdr.pRowID = '" & POID & "' And en.ContextType = '11' " & _
                " "
            strSql &= " UNION " & _
               " Select '10' As ContextType, en.EnclType As EncType, en.recAddDt As EncUpDt, en.ContextID, 0 As IsRead, " & _
               " POItemHdr.pRowID As POItemHdrID, POHdr.pRowID As POID, en.pRowID As EnclID, ISNULL(en.IsImportant,0) As IsImportant, " & _
               " '' As FileIcon, '' As ImagePathID, '' As ImageName, dtl.pRowID As POItemDtlID " & _
               " From Enclosures en " & _
               " Inner Join POTnA On POTnA.pRowID = en.ContextID " & _
               " Inner Join POItemDtl dtl on dtl.pRowID = POTnA.POItemDtlRowID " & _
               " Inner Join POItemHdr On POItemHdr.pRowID = dtl.POItemHdrID " & _
               " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
               " Where POHdr.pRowID = '" & POID & "' And en.ContextType = '41' " & _
               " Order by ContextType, EncType "


            strSql &= "             " & Chr(253) & "            "
            strSql &= "" & _
                " Select Case MainID When '41' Then '10' Else MainID End As ContextType, SubID As EncType, SubDescr As EnclTypeDescr " & _
                " From sysData22 " & _
                " Where GenID = '11' And MainID in ('11','41') " & _
                " Order by ContextType desc, EncType "

            dsTemp = CommonFxn.GetData(strSql)
            If dsTemp Is Nothing OrElse dsTemp.Tables.Count < 3 OrElse dsTemp.Tables(0).Rows.Count < 1 Then Return rowIndex & "~No Item Found"

            dtItem = dsTemp.Tables(0)
            dtEncl = dsTemp.Tables(1)
            dtCols = dsTemp.Tables(2)

            sb.Append("<table id='tblPOItem_" & POID & "' cellspacing=0 cellpadding=2 >" & _
            FormatGridItem(CommonFxn, dtCols, dtItem.Rows.Count, POID, rowIndex))

            Dim strValue, strValue1, lnk As String
            For i = 0 To dtItem.Rows.Count - 1

                sVal2 = "POItemEntry.aspx?OptionID=301015000&mode=2&POID=" & Trim(dtItem.Rows(i).Item("POID")) & "&DtlID=" & Trim(dtItem.Rows(i).Item("pRowID")) & "&ItemID="
                sLink = "<a class='questions' target='_blank' href = " & sVal2 & ">"

                sb.Append("<tr>")
                sb.Append("<td align='center' class='BorderBottomSilver BorderRightSilver BorderLeftSilver questext2'>" & i + 1)
                sb.Append("</td>")

                ' CheckBox
                sb.Append("<td align='middle' valign='middle' class='BorderBottomSilver BorderRightSilver questext2' style='background-color:white;'>")
                sb.Append("<input type='checkbox' id='chk" & POID & "_" & i & "' value='" & Trim(dtItem.Rows(i).Item("ItemID")) & "' />")
                sb.Append("</td>")

                ' Expand/Collapse
                sb.Append("<td nowrap valign='middle' align='center' onclick=javascript:ExpandPOItem(" & i & ",'" & Trim(dtItem.Rows(i).Item("POItemDtlID")) & "') class='BorderRightSilver BorderBottomSilver questext2' style='cursor:pointer; background-color:white;'>&nbsp;")
                sb.Append("<img id='imgPOItem_Expand_" & Trim(dtItem.Rows(i).Item("POItemDtlID")) & "' name='imgPOItem_Expand_" & Trim(dtItem.Rows(i).Item("POItemDtlID")) & "' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath))
                sb.Append("/sysImages/Plus.gif' style='cursor: pointer;' />")
                sb.Append("&nbsp;</td>")

                ' Item Descr
                sb.Append("<td align='Left' valign='middle' class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;")
                sb.Append(sLink & dtItem.Rows(i)("CustomerItemRef") & "</a>")
                sb.Append("&nbsp;</td>")

                ' Hologram No
                sb.Append("<td align='Left' valign='middle' class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;")
                sb.Append("<a class='questions' href=javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtItem.Rows(i)("ItemID") & Chr(34) & ")>" & dtItem.Rows(i)("HologramNo") & "</a>")
                sb.Append("&nbsp;</td>")

                ' Test Report
                sb.Append("<td nowrap align='Left' valign='middle' class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;")
                If Trim(dtItem.Rows(i)("POTnARowID")) = "" Then
                    sb.Append("Not Applicable")
                ElseIf IsDBNull(dtItem.Rows(i)("TestValidUpTo")) Then
                    sb.Append("<a href=javascript:jsCallMasterForm('TESTRA','" & dtItem.Rows(i)("POTnARowID") & "','301016000','01') class='AncHomePage'>Pending</a>")
                ElseIf IsDBNull(dtItem.Rows(i)("DeliveryDt")) OrElse dtItem.Rows(i)("TestValidUpTo") >= dtItem.Rows(i)("DeliveryDt") Then
                    sb.Append("<a href=javascript:jsCallMasterForm(" & Chr(34) & "TESTRA" & Chr(34) & "," & Chr(34) & "" & dtItem.Rows(i)("POTnARowID") & "" & Chr(34) & "," & Chr(34) & "301016000" & Chr(34) & "," & Chr(34) & "01" & Chr(34) & ") class='AncHomePage'>" & Format(dtItem.Rows(i)("TestValidUpTo"), "dd-MMM-yyyy") & "</a>")
                Else
                    sb.Append("<a href=javascript:jsCallMasterForm(" & Chr(34) & "TESTRA" & Chr(34) & "," & Chr(34) & "" & dtItem.Rows(i)("POTnARowID") & "" & Chr(34) & "," & Chr(34) & "301016000" & Chr(34) & "," & Chr(34) & "01" & Chr(34) & ") class='ErrorMessage Bold'>" & Format(dtItem.Rows(i)("TestValidUpTo"), "dd-MMM-yyyy") & "</a>")
                End If
                sb.Append("&nbsp;</td>")

                ' Enclosures Columns
                For j = 0 To dtCols.Rows.Count - 1
                    dr = dtEncl.Select("POItemDtlID = '" & Trim(dtItem.Rows(i)("POItemDtlID")) & "' And ContextType = '" & Trim(dtCols.Rows(j)("ContextType")) & "' And EncType = '" & Trim(dtCols.Rows(j)("EncType")) & "'", "EncUpDt desc")

                    If dtCols.Rows(j)("ContextType") = "11" Then    'Item Enclosures
                        sVal2 = ""
                        lnk = "jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(i)("ItemID")) & Chr(34) & "," & Chr(34) & "11" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(Trim(dtItem.Rows(i)("ItemNo")), 2) & Chr(34) & "," & Chr(34) & "301061000" & Chr(34) & ")"

                        For m = 0 To Math.Min(dr.Length, 3) - 1
                            If Trim(dr(m).Item("ImageName")) <> "" Then
                                If Trim(dr(m).Item("FileIcon")) <> "" Then
                                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dr(m).Item("FileIcon"))
                                Else : strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                                End If
                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                                   "DownloadFile.aspx?FileName=Output/Enclousers/" & Trim(dr(m).Item("ImageName")) & "&PathToken=" & Trim(dr(m).Item("ImagePathID"))
                                sVal2 &= "<img style='cursor: pointer' title='click here to download' alt='Encl' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>&nbsp;"
                            End If
                            sVal2 &= "<a class='questions' style='" & IIf(Val(dr(m)("IsRead")) > 0, "color:Green;background-color:#F0FBF1;", "") & "' href=javascript:" & lnk & ">" & CommonFxn.DateCheck.DateToString(dr(m)("EncUpDt")) & "</a><input type='checkbox' onchange=javascript:changeImportance('" & dr(m)("EnclID") & "',this.checked) title='Check to Mark Important' " & IIf(dr(m)("IsImportant"), "checked", "") & " /></br>"
                        Next
                        If String.IsNullOrEmpty(sVal2) Then
                            sVal2 = "UploadEncl(" & Chr(34) & "11" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(i)("ItemID")) & Chr(34) & "," & Chr(34) & Trim(dtCols.Rows(j)("EncType")) & Chr(34) & ",'chk" & POID & "_" & i & "'," & Chr(34) & POID & Chr(34) & "," & rowIndex & ")"
                            sVal2 = "<a style='color:#0582b6; text-decoration:none;' href=javascript:" & sVal2 & ">Upload</a><input type='checkBox' title='Check to Mark Important' id='chk" & POID & "_" & i & "'/>"
                        End If
                    Else    ' Activity Enclosures
                        sVal2 = dr.Length.ToString()
                        If dr.Length > 0 Then
                            lnk = "javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(i)("POItemDtlID")) & Chr(34) & "," & Chr(34) & "301016000" & Chr(34) & ")"
                            sVal2 = "<a class='questions' href=" & lnk & ">" & sVal2 & "</a>"
                        End If
                    End If
                    sb.Append("<td nowrap align='center' valign='middle' class='BorderRightSilver BorderBottomSilver questext2'>" & sVal2.ToString() & "</td>")
                Next

                sb.Append("</tr>")

                ' Extra Row For POTnA Activities
                sb.Append("<tr id='trPOItemExpand_" & Trim(dtItem.Rows(i).Item("POItemDtlID")) & "' style='display:none;'>")
                sb.Append("<td class='BorderBottomSilver BorderLeftSilver'></td>")
                sb.Append("<td colspan='2' class='BorderBottomSilver'></td>")
                sb.Append("<td align='left' id='tdPOItemExpand_" & Trim(dtItem.Rows(i).Item("POItemDtlID")) & "' style='padding:20px;' class='BorderBottomSilver BorderRightSilver' colspan='" & (dtCols.Rows.Count + 3) & "'></td>")
                sb.Append("</tr>")
            Next

            sb.Append("</table>")

            Return rowIndex & "~" & sb.ToString()
        End Function

        <System.Web.Script.Services.ScriptMethod()> _
        <System.Web.Services.WebMethod()> _
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Shared Function LoadActivityDetails(ByVal POItemDtlID As String, ByVal rowIndex As String) As String
            Dim strSql, sVal2, sLink, sActivityID As String
            Dim dsTemp As DataSet
            Dim dtEncl, dtActivity, dtCols As DataTable
            Dim dr() As DataRow
            Dim k As Int16

            Dim sb As StringBuilder = New StringBuilder
            Dim CommonFxn As CommonLayer.Common = HttpContext.Current.Session("CommonFxn")
            Dim FrontObject As BuyerEaseBH.FrontCommon = New FrontCommon(CommonFxn)
            sActivityID = ""

            strSql = "Select POTnA.pRowID, gdActivity.MainDescr As ActivityDescr, dtl.pRowID As POItemDtlID, POTnA.EstimatedDt, POTnA.ActivityID " & _
                " From POItemHdr POIH " & _
                " Inner Join POItemDtl dtl on dtl.POItemHdrID = POIH.pRowID And dtl.ItemID = POIH.ItemID " & _
                " Inner Join POTnA On POTnA.POItemDtlRowID = dtl.pRowID " & _
                " Left Join GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = POTnA.ActivityID " & _
                " Where dtl.pRowID = '" & POItemDtlID & "' " & _
                " /*Order by POTnA.EstimatedDt*/ " & _
                " " & _
                " UNION " & _
                " " & _
                " Select POTnA.pRowID, gdActivity.MainDescr + ' - (Initial PO)' As ActivityDescr, dtl1.pRowID As POItemDtlID, POTnA.EstimatedDt, POTnA.ActivityID " & _
                " From POItemDtl dtl " & _
                " Inner Join POItemHdr POIH On POIH.pRowID = dtl.POItemHdrID And POIH.ItemID = dtl.ItemID " & _
                " Inner Join POHdr On POHdr.pRowID = POIH.POID " & _
                " Inner Join POItemDtl dtl1 ON dtl1.ItemID = dtl.ItemID And dtl1.pRowID <> dtl.pRowID " & _
                " Inner Join ItemMst itm On itm.pRowID = dtl.ItemID " & _
                " Inner Join POItemHdr POIH1 On POIH1.pRowID = dtl1.POItemHdrID " & _
                " Inner Join POHdr POHdr1 On POHdr1.pRowID = POIH1.POID And POHdr1.CustomerID = POHdr.CustomerID And POHdr1.VendorID = POHdr.VendorID " & _
                "       And POHdr1.pRowID <> POHdr.pRowID And POHdr1.OrderType = 0 " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Left Join GenMst gdProd On gdProd.pGenRowID = itm.ProdID And gdProd.GenID ='035' " & _
                " Inner Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,gdProd.ChrVal2)) " & _
                " Inner Join TnAInspecRoute tm On tm.TnAHdrID = TnAMst.pRowID And tm.NotRqdForRepeat = 1 " & _
                " Inner Join POTnA On POTnA.POItemDtlRowID = dtl1.pRowID And POTnA.ActivityID = tm.ActivityID " & _
                " Inner Join GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = POTnA.ActivityID " & _
                " Where dtl.pRowID = '" & POItemDtlID & "' " & _
                " Order by POTnA.ActivityID, POTnA.EstimatedDt "

            strSql &= "             " & Chr(253) & "            "
            strSql &= "" & _
                " Select en.ContextType, en.EnclType, en.recAddDt As EncUpDt, en.ContextID, ISNULL(en.IsRead,0) As IsRead, " & _
                " POIH.pRowID As POItemHdrID, POTna.pRowID As ActivityID, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(en.ImageExtn)),'') As FileIcon, " & _
                " ISNULL(en.ImagePathID,'') As ImagePathID, ISNULL(en.ImageName,'') As ImageName, en.pRowID As EnclID, ISNULL(en.IsImportant,0) As IsImportant " & _
                " From POItemHdr POIH " & _
                " Inner Join POItemDtl dtl on dtl.POItemHdrID = POIH.pRowID And dtl.ItemID = POIH.ItemID " & _
                " Inner Join POTnA On POTnA.POItemDtlRowID = dtl.pRowID " & _
                " Inner Join Enclosures en On en.ContextType = '41' and en.ContextID = POTnA.pRowID " & _
                " Where dtl.pRowID = '" & POItemDtlID & "' " & _
                " /*Order by EnclType*/ " & _
                " " & _
                " UNION " & _
                " " & _
                " Select en.ContextType, en.EnclType, en.recAddDt As EncUpDt, en.ContextID, ISNULL(en.IsRead,0) As IsRead, " & _
                " POIH.pRowID As POItemHdrID, POTna.pRowID As ActivityID, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(en.ImageExtn)),'') As FileIcon, " & _
                " ISNULL(en.ImagePathID,'') As ImagePathID, ISNULL(en.ImageName,'') As ImageName, en.pRowID As EnclID, ISNULL(en.IsImportant,0) As IsImportant " & _
                " From POItemDtl dtl " & _
                " Inner Join POItemHdr POIH On POIH.pRowID = dtl.POItemHdrID And dtl.ItemID = POIH.ItemID " & _
                " Inner Join POHdr On POHdr.pRowID = POIH.POID " & _
                " Inner Join POItemDtl dtl1 ON dtl1.ItemID = dtl.ItemID And dtl1.pRowID <> dtl.pRowID " & _
                " Inner Join ItemMst itm On itm.pRowID = dtl.ItemID " & _
                " Inner Join POItemHdr POIH1 On POIH1.pRowID = dtl1.POItemHdrID " & _
                " Inner Join POHdr POHdr1 On POHdr1.pRowID = POIH1.POID And POHdr1.CustomerID = POHdr.CustomerID And POHdr.VendorID = POHdr1.VendorID " & _
                "       And POHdr1.pRowID <> POHdr.pRowID And POHdr1.OrderType = 0 " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Left Join GenMst gdProd On gdProd.pGenRowID = itm.ProdID And gdProd.GenID ='035' " & _
                " Inner Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,gdProd.ChrVal2)) " & _
                " Inner Join TnAInspecRoute tm On tm.TnAHdrID = TnAMst.pRowID And tm.NotRqdForRepeat = 1 " & _
                " Inner Join POTnA On POTnA.POItemDtlRowID = dtl1.pRowID And POTnA.ActivityID = tm.ActivityID " & _
                " Inner Join Enclosures en On en.ContextType = '41' and en.ContextID = POTnA.pRowID " & _
                " Where dtl.pRowID = '" & POItemDtlID & "' " & _
                " Order by EnclType "


            strSql &= "             " & Chr(253) & "            "
            strSql &= "" & _
                " Select MainID As ContextType, SubID As EncType, SubDescr As EnclTypeDescr " & _
                " From sysData22 " & _
                " Where GenID = '11' And MainID in ('41') " & _
                " Order by ContextType desc, EncType "

            dsTemp = CommonFxn.GetData(strSql)
            If dsTemp Is Nothing OrElse dsTemp.Tables.Count < 3 OrElse dsTemp.Tables(0).Rows.Count < 1 Then Return POItemDtlID & "~No Activity Found"

            dtActivity = dsTemp.Tables(0)
            dtEncl = dsTemp.Tables(1)
            dtCols = dsTemp.Tables(2)

            Dim strValue, strValue1, lnk As String
            sb.Append("<table id='tblPOItem_" & POItemDtlID & "' cellspacing=0 cellpadding=2 >")

            ' ========== Column Heading ================'
            ' Row 1
            sb.Append("<tr style='height:25px;'>")
            sb.Append("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderRightSilver BorderLeftSilver BorderTopSilver'>Sr. No.</td>")
            sb.Append("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderRightSilver BorderTopSilver'>&nbsp;Activity&nbsp;</td>")
            sb.Append("<td align='center' colspan='" & dtCols.Select("ContextType = '41'").Length & "' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderRightSilver BorderTopSilver'>&nbsp;Activity Enclosures&nbsp;</td>")
            sb.Append("</tr>")
            ' Row 2
            sb.Append("<tr style='height:25px;'>")
            For i = 0 To dtCols.Rows.Count - 1
                sb.Append("<td align='center' valign='middle' class=' silver Bold XXSmall BorderRightSilver BorderTopSilver'>&nbsp;")
                sb.Append(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~67~" & Trim(dtCols.Rows(i)("EncType")))))
                sb.Append("&nbsp;</td>")
            Next
            sb.Append("</tr>")
            ' ========== Column Heading ================'

            For i = 0 To dtActivity.Rows.Count - 1
                ' Do not print duplicate Activity
                If sActivityID = Trim(dtActivity.Rows(i)("ActivityID")) AndAlso dtEncl.Select("ActivityID = '" & Trim(dtActivity.Rows(i)("pRowID")) & "' And ContextType = '41'").Length < 1 Then
                    Continue For
                End If

                If sActivityID <> Trim(dtActivity.Rows(i)("ActivityID")) Then k += 1

                sVal2 = "javascript:jsCallMasterForm('CAL','" & Trim(dtActivity.Rows(i).Item("POItemDtlID")) & "','301016000') "
                sLink = "<a class='questions' href = " & sVal2 & ">"

                sb.Append("<tr>")
                sb.Append("<td align='center' class='" & IIf(sActivityID <> dtActivity.Rows(i)("ActivityID"), "BorderTopSilver", "") & " BorderRightSilver BorderLeftSilver questext2'>" & IIf(sActivityID <> Trim(dtActivity.Rows(i)("ActivityID")), k.ToString(), ""))
                sb.Append("</td>")

                ' Activity Descr
                sb.Append("<td align='Left' valign='middle' class='BorderRightSilver " & IIf(sActivityID <> dtActivity.Rows(i)("ActivityID"), "BorderTopSilver", "") & "  questext2'>&nbsp;")
                If sActivityID <> Trim(dtActivity.Rows(i)("ActivityID")) Then
                    sb.Append(sLink & dtActivity.Rows(i)("ActivityDescr") & "</a>")
                End If
                sb.Append("&nbsp;</td>")

                ' Enclosures Columns
                For j = 0 To dtCols.Rows.Count - 1
                    dr = dtEncl.Select("ActivityID = '" & Trim(dtActivity.Rows(i)("pRowID")) & "' And ContextType = '" & Trim(dtCols.Rows(j)("ContextType")) & "' And EnclType = '" & Trim(dtCols.Rows(j)("EncType")) & "'", "EncUpDt desc")
                    If dtCols.Rows(j)("ContextType") = "41" Then    'Item Enclosures
                        sVal2 = ""
                        lnk = "jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtActivity.Rows(i)("pRowID")) & Chr(34) & "," & Chr(34) & "41" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "301061000" & Chr(34) & ")"
                        'Show only Top 3 Enclosures
                        For m = 0 To Math.Min(dr.Length, 3) - 1
                            If Trim(dr(m).Item("ImageName")) <> "" Then
                                If Trim(dr(m).Item("FileIcon")) <> "" Then
                                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dr(m).Item("FileIcon"))
                                Else : strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                                End If
                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                                   "DownloadFile.aspx?FileName=Output/Enclousers/" & Trim(dr(m).Item("ImageName")) & "&PathToken=" & Trim(dr(m).Item("ImagePathID"))
                                sVal2 &= "<img style='cursor: pointer' title='click here to download' alt='Encl' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>&nbsp;"
                            End If
                            sVal2 &= "<a class='questions' style='" & IIf(CType(dr(m)("IsRead"), Boolean), "color:Green;background-color:#F0FBF1;", "") & "' href=javascript:" & lnk & ">" & CommonFxn.DateCheck.DateToString(dr(m)("EncUpDt")) & "</a><input type='checkbox' onchange=javascript:changeImportance('" & dr(m)("EnclID") & "',this.checked) title='Check to Mark Important' " & IIf(dr(m)("IsImportant"), "checked", "") & " /></br>"
                        Next
                        If String.IsNullOrEmpty(sVal2) AndAlso sActivityID <> Trim(dtActivity.Rows(i)("ActivityID")) Then
                            sVal2 = "UploadEncl(" & Chr(34) & "41" & Chr(34) & "," & Chr(34) & Trim(dtActivity.Rows(i)("pRowID")) & Chr(34) & "," & Chr(34) & Trim(dtCols.Rows(j)("EncType")) & Chr(34) & "," & Chr(34) & "chkPOItem" & POItemDtlID & "_" & i & Chr(34) & "," & Chr(34) & POItemDtlID & Chr(34) & "," & rowIndex & ")"
                            sVal2 = "<a style='color:#0582b6; text-decoration:none;' href=javascript:" & sVal2 & ">Upload</a><input type='checkbox' title='Check to Mark Important' id='chkPOItem" & POItemDtlID & "_" & i & "' />"
                        End If
                    Else
                        sVal2 = dr.Length.ToString()
                    End If
                    sb.Append("<td nowrap align='center' valign='middle' class='BorderRightSilver " & IIf(sActivityID <> Trim(dtActivity.Rows(i)("ActivityID")), "BorderTopSilver", "") & "  questext2'>" & sVal2.ToString() & "</td>")
                Next

                sb.Append("</tr>")
                sActivityID = dtActivity.Rows(i)("ActivityID")
            Next
            sb.Append("<tr><td colspan='" & 2 + dtCols.Rows.Count & "' class='BorderTopSilver'></tr>")
            sb.Append("</table>")

            Return POItemDtlID & "~" & sb.ToString()
        End Function
#End Region

#Region " Display Data "
        Public Sub FillGrid()
            If IsNothing(dtPO) Then Exit Sub
            Dim j As Int16

            Dim sVal2, sPOLink, custEnclLink, strValue, strValue1, lnk As String
            Dim maxETD As Object = Nothing
            Dim dr() As DataRow

            sPOLink = "" : custEnclLink = ""

            Response.Write("<table id='tblHeader' class='tblHeader' cellspacing='0' cellpadding='1' width='100%' border='" & IIf(OpenMode = 0, "0", "1") & "'>")

            ' ---------------- Heading -----------------------------------------------------------------
            FormatGrid()
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Details -----------------------------------------------------------------

            For i = 0 To dtPO.Rows.Count - 1
                If OpenMode = 0 Then
                    sVal2 = "javascript:jsCallMasterForm('PO_CALENDAR','" & Trim(dtPO.Rows(i).Item("POID")) & "','301015000') "
                    sPOLink = "<a class='questions' href = " & sVal2 & ">"
                    sVal2 = "javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtPO.Rows(i).Item("CustomerID")) & Chr(34) & "," & Chr(34) & "01" & Chr(34) & "," & Chr(34) & Trim(dtPO.Rows(i).Item("Customer")) & Chr(34) & "," & Chr(34) & "301052000" & Chr(34) & ")"
                    custEnclLink = "<a class='questions' href = '" & sVal2 & "'>"
                End If

                ' Row start
                Response.Write("<tr id='trPO_" & i.ToString() & "' name='trPO_" & i.ToString() & "' style='height:22px;'>")

                ' Sr. No.
                Response.Write("<td align='middle' valign='middle' class='BorderTopSilver BorderRightSilver questext2' style='background-color:white;'>" & (i + 1).ToString() & "</td>")

                ' CheckBox
                Response.Write("<td align='middle' valign='middle' class='BorderTopSilver BorderRightSilver questext2' style='background-color:white;'>")
                Response.Write("<input type='checkbox' id='chkPO_" & i & "' value='" & Trim(dtPO.Rows(i).Item("POID")) & "' /></td>")

                ' Expand/Collapse Image
                Response.Write("<td valign='middle' align='center' onclick=javascript:ExpandPO(" & i & ",'" & Trim(dtPO.Rows(i).Item("POID")) & "') class='BorderRightSilver BorderTopSilver questext2' style='padding:5px;cursor:pointer; background-color:white;'>")
                Response.Write("<img id='imgPO_Expand_" & i & "' name='imgPO_Expand_" & i & "' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                & "/sysImages/Plus.gif'/></td>")

                ' Buyer Po No.
                Response.Write("<td align='Left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
                Response.Write(sPOLink & Trim(dtPO.Rows(i).Item("BuyerPONo")) & "</a>&nbsp;</td>")

                ' Buyer PODate
                Response.Write("<td align='center' nowrap valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(sPOLink & CommonFxn.DateCheck.DateToString(dtPO.Rows(i).Item("BuyerPODt")) & "</a></td>")

                ' Customer
                Response.Write("<td align='Left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(custEnclLink & Trim(dtPO.Rows(i).Item("Customer")) & "</a></td>")

                ' Vendor
                Response.Write("<td align='Left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(sPOLink & Trim(dtPO.Rows(i).Item("Vendor")) & "</a></td>")

                ' MR
                Response.Write("<td align='Left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(sPOLink & Trim(dtPO.Rows(i).Item("MR")) & "</a>&nbsp;</td>")

                ' Item Count
                Response.Write("<td align='center' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(sPOLink & Trim(dtPO.Rows(i).Item("ItemCount")) & "</a></td>")


                ' Enclosures Columns
                For j = 0 To dtCols.Rows.Count - 1
                    dr = dtItem.Select("ContextType = '" & Trim(dtCols.Rows(j)("ContextType")) & "' And POID = '" & Trim(dtPO.Rows(i)("POID")) & "' And EncType = '" & Trim(dtCols.Rows(j)("EncType")) & "'", "EncUpDt desc")
                    If dtCols.Rows(j)("ContextType") = "51" Then    'PO Enclosures
                        sVal2 = ""
                        lnk = "jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtPO.Rows(i)("POID")) & Chr(34) & "," & Chr(34) & "51" & Chr(34) & "," & Chr(34) & "PO-" & Trim(dtPO.Rows(i)("POID")) & Chr(34) & "," & Chr(34) & "301061000" & Chr(34) & ")"
                        For m = 0 To Math.Min(dr.Length, 3) - 1
                            If Trim(dr(m).Item("ImageName")) <> "" Then
                                If Trim(dr(m).Item("FileIcon")) <> "" Then
                                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dr(m).Item("FileIcon"))
                                Else : strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                                End If
                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                                   "DownloadFile.aspx?FileName=Output/Enclousers/" & Trim(dr(m).Item("ImageName")) & "&PathToken=" & Trim(dr(m).Item("ImagePathID"))
                                sVal2 &= "<img style='cursor: pointer' title='click here to download' alt='Encl' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>&nbsp;"
                            End If
                            sVal2 &= "<a class='questions' style='" & IIf(Val(dr(m)("IsRead")) > 0, "color:Green;background-color:#F0FBF1;", "") & "' href=javascript:" & lnk & ">" & CommonFxn.DateCheck.DateToString(dr(m)("EncUpDt")) & "</a><input type='checkbox' onchange=javascript:changeImportance('" & dr(m)("EnclID") & "',this.checked) title='Check to Mark Important' " & IIf(Val(dr(m)("IsImportant")) > 0, "checked", "") & "/></br>"
                        Next
                        If String.IsNullOrEmpty(sVal2) Then
                            sVal2 = "UploadEncl(" & Chr(34) & "51" & Chr(34) & "," & Chr(34) & Trim(dtPO.Rows(i)("POID")) & Chr(34) & "," & Chr(34) & Trim(dtCols.Rows(j)("EncType")) & Chr(34) & ",'chkPOIsImp_" & i & "','','')"
                            sVal2 = "<a style='color:#0582b6; text-decoration:none;' href=javascript:" & sVal2 & ">Upload</a><input type='checkbox' title='Check to Mark Important' id='chkPOIsImp_" & i & "'/>"
                        End If
                    ElseIf dr.Length > 0 Then
                        sVal2 = dr(0)("EnclCount").ToString()
                    Else
                        sVal2 = "0"
                    End If
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>" & sVal2.ToString() & "</td>")
                Next

                Response.Write("</tr>")
                Response.Write("<tr id='trPOExpand_" & i.ToString() & "' style='display:none;'>")
                Response.Write("<td colspan = '2' class='BorderTopSilver'></td>")
                Response.Write("<td align='left' id='tdPOExpand_" & i.ToString() & "' style='padding:20px;' class='BorderTopSilver' colspan='" & PO_ColSpan - 2 & "'></td>")
                Response.Write("</tr>")
            Next


            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='" & PO_ColSpan & "' align='right' valign='middle' class='BorderTopSilver questext2'>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            'Extra row with display none for Header Freeze to work properly, do not delete following <tr> tag
            Response.Write("<tr style='display:none;'>")
            Response.Write("<td nowrap colspan='" & PO_ColSpan & "'>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
            ' ------------------------------------------------------------------------------------------
        End Sub

        Private Sub FormatGrid()
            Dim i, colspan As Int16
            PO_ColSpan = 0

            ' Row 1
            Response.Write("<tr style='height:32px;'>")
            Response.Write("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='FirstHeaderCell silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderLeftSilver BorderTopSilver'>Sr. No.</td>")
            Response.Write("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:bottom;' class='FirstHeaderCell silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'><input type='checkbox' id='chkPO' name='chkPO' onchange='javascript:SelectAllChk(this.checked)'/></td>")
            Response.Write("<td colspan = '2' align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Buyer PONo&nbsp;</td>")
            Response.Write("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Buyer PO Date&nbsp;</td>")
            Response.Write("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Vendor&nbsp;</td>")
            Response.Write("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;MR&nbsp;</td>")
            Response.Write("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;No. Of Items&nbsp;</td>")
            colspan = dtCols.Select("ContextType = '51'").Length
            PO_ColSpan += colspan
            Response.Write("<td align='center' colspan='" & colspan & "' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;PO Enclosures&nbsp;</td>")
            colspan = dtCols.Select("ContextType = '11'").Length
            PO_ColSpan += colspan
            Response.Write("<td align='center' colspan='" & colspan & "' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;PO Item Enclosures&nbsp;</td>")
            colspan = dtCols.Select("ContextType = '10'").Length
            PO_ColSpan += colspan
            Response.Write("<td align='center' colspan='" & colspan & "' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Activity Enclosures&nbsp;</td>")

            ' Row 2
            Response.Write("<tr style='height:32px;'>")
            For i = 0 To dtCols.Rows.Count - 1
                Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;")
                If Trim(dtCols.Rows(i)("ContextType")) = "51" Then
                    Response.Write("<span onclick=javascript:UploadEnclForMultipleContextID('51','" & Trim(dtCols.Rows(i)("EncType")) & "') style='" & IIf(Trim(dtCols.Rows(i)("ContextType")) = "51", "color:#0582b6;cursor:pointer;", "") & "'" & ">")
                End If

                Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Trim(dtCols.Rows(i)("ContextType")) = "11", "65", IIf(Trim(dtCols.Rows(i)("ContextType")) = "51", "66", "67")) & "~" & Trim(dtCols.Rows(i)("EncType")))))

                If Trim(dtCols.Rows(i)("ContextType")) = "51" Then
                    Response.Write("</span>")
                End If
                Response.Write("&nbsp;</td>")
            Next
            Response.Write("</tr>")
            PO_ColSpan += 9
        End Sub

        Private Shared Function FormatGridItem(ByVal CommonFxn As CommonLayer.Common, ByVal dtCols As DataTable, ByVal ItemCount As Int16, ByVal POID As String, ByVal rowIndex As String) As String
            Dim i As Int16
            Dim sb As StringBuilder = New StringBuilder()

            ' Row 1
            sb.Append("<tr style='height:28px;'>")
            sb.Append("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderRightSilver BorderLeftSilver BorderTopSilver BorderBottomSilver'>Sr. No.</td>")
            sb.Append("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'><input type='checkbox' id='chkItem' name='chkItem' onchange='javascript:SelectAllChkItem(this.checked," & ItemCount & "," & Chr(34) & POID & Chr(34) & ")'/></td>")
            sb.Append("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver'></td>")
            sb.Append("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderRightSilver BorderTopSilver BorderBottomSilver'>&nbsp;PO Item&nbsp;</td>")
            sb.Append("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderRightSilver BorderTopSilver BorderBottomSilver'>&nbsp;Hologram No.&nbsp;</td>")
            sb.Append("<td align='center' rowspan='2' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderRightSilver BorderTopSilver BorderBottomSilver'>&nbsp;Test Report&nbsp;</td>")
            sb.Append("<td align='center' colspan='" & dtCols.Select("ContextType = '11'").Length & "' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderRightSilver BorderTopSilver BorderBottomSilver'>&nbsp;PO Item Enclosures&nbsp;</td>")
            sb.Append("<td align='center' colspan='" & dtCols.Select("ContextType = '10'").Length & "' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderRightSilver BorderTopSilver BorderBottomSilver'>&nbsp;Activity Enclosures&nbsp;</td>")
            sb.Append("</tr>")

            ' Row 2
            sb.Append("<tr style='height:28px;'>")
            For i = 0 To dtCols.Rows.Count - 1
                sb.Append("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderBottomSilver'>&nbsp;")
                If Trim(dtCols.Rows(i)("ContextType")) = "11" Then
                    sb.Append("<span onclick=javascript:UploadEnclForMultipleContextID_Item('11','" & Trim(dtCols.Rows(i)("EncType")) & "'," & ItemCount & ",'" & POID & "'," & rowIndex & ") style='" & IIf(Trim(dtCols.Rows(i)("ContextType")) = "11", "color:#0582b6;cursor:pointer;", "") & "'" & ">")
                End If

                sb.Append(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(Trim(dtCols.Rows(i)("ContextType")) = "11", "65", "67") & "~" & Trim(dtCols.Rows(i)("EncType")))))

                If Trim(dtCols.Rows(i)("ContextType")) = "11" Then
                    sb.Append("</span>")
                End If
                sb.Append("&nbsp;</td>")
            Next
            sb.Append("</tr>")
            Return sb.ToString()
        End Function

#End Region

#Region " Update "
        <System.Web.Script.Services.ScriptMethod()> _
        <System.Web.Services.WebMethod()> _
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Shared Sub ChangeEnclImportance(ByVal EnclID As String, ByVal IsImportant As String)
            Dim strSql As String
            Dim CommonFxn As CommonLayer.Common = HttpContext.Current.Session("CommonFxn")
            Dim FrontObject As BuyerEaseBH.FrontCommon = New FrontCommon(CommonFxn)

            strSql = "Update Enclosures Set IsImportant = " & Val(IsImportant) & ", recDt = getDate(), recUser = '" & CommonFxn.User.ID & "' Where pRowID = '" & EnclID & "'"
            CommonFxn.ExecuteQuery(strSql)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX ---------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EFiling,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ----- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("TableLock", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/TableLock.js")
            ' -----------------------------------------------------------------------

            ' ----- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('EFILING', EFiling, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ----- Global Variable Intialization for C1 Wondow Object --------------
            sbScript.Append(" _gsC1Win = '" & C1Window1.ClientID & "';" & vbNewLine)
            ' -----------------------------------------------------------------------

            sbScript.Append("function pLoad(){" & vbNewLine)
            sbScript.Append("   document.scrollingElement.scrollTop = " & IIf(Trim(Request("hdTnAPending_ScrollPosY")) = "", 0, Trim(Request("hdTnAPending_ScrollPosY"))) & "; " & vbNewLine)
            sbScript.Append("   document.scrollingElement.scrollLeft = " & IIf(Trim(Request("hdTnAPending_ScrollPosX")) = "", 0, Trim(Request("hdTnAPending_ScrollPosX"))) & "; " & vbNewLine)
            sbScript.Append("   TableLock('tblHeader', 'lockCell', 'Header', 'FirstHeaderCell');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace