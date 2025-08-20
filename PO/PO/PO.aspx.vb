Namespace BuyerEaseBH

    Partial Class PO
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtDtl As DataTable
        Public Dataset As New DataSet
        Public strGenTypeID, strOptionID, strPOTypes, strPOTypesDescr, strGenID, strMainID, strpRowID, _
             strParamText, strRefID, strItemID, strParamString, arrParamString() As String
        Public intMode, intDtFormat, intPosition As Integer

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

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            strPOTypes = Trim(Request("POTypes"))
            strParamString = Trim(Request("ParamInfo"))     ' Advance Search

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            strPOTypesDescr = POFxn.GetPOTypeDescr(strPOTypes)

            ' -- Advance Search String -------------------------------------
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            ' --------------------------------------------------------------
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
                End If
            Next

            dtDtl = FillData()
            Me.Title = "Sampling"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable

            Dim strSql, strValue, strValue1, strCommentView As String

            ' ---------------------------------------------------------------------------
            strSql = "Select POHdr.pRowID, ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.IIPoNo, POHdr.ReciptDate, POHdr.Status, " & _
                " POHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(POHdr.SeasonID,'null') As SeasonID, ISNULL(GenSea.MainDescr,'[Not Defined]') as Season, " & _
                " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                " ISNULL(POHdr.DeptID,'') As CustomerDepartmentID, ISNULL(GenDept.MainDescr,'') as CustomerDepartment, " & _
                " POHdr.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(POHdr.MerchID,'') As MerchendiserID, ISNULL(Mer.DisplayName,'') as Merchendiser, " & _
                " ISNULL(POHdr.TeamID, '') as TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, ISNULL(teamCo.UserName,'') as Coordinator, " & _
                " ISNULL(POHdr.MRTeam, '') as MRTeam, ISNULL(umMR.UserName,'') as MR,  " & _
                " ISNULL(POHdr.QRID, '') as QRID, ISNULL(umQR.UserName,'') as QR, " & _
                " ISNULL(POHdr.LRID, '') as LRID, ISNULL(umLR.UserName,'') as LR, " & _
                " ISNULL(POHdr.QPAID, '') as QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
                " ISNULL(GenPOLvl.MainDescr,'') as POLevelDescr, POHdr.OrderType, " & _
                " ISNULL(GenC.MainDescr,'') as CurrencyDescr, ISNULL(GenP.MainDescr,'') as PriceTermDescr, " & _
                " ISNULL(GenPay.MainDescr, '') as PaymentDescr, " & _
                " ISNULL(POHdr.ShipmentTerms,'') as ShipmentTerms, ISNULL(GenS.MainDescr,'') as ShipModeDescr, " & _
                " ISNULL(POHdr.POCancelReasonID, '') as POCancelReasonID, " & _
                " ISNULL(gdCancelReason.MainDescr, POHdr.POCancelReasonDescr) as POCancelReasonDescr, " & _
                " POHdr.ColorID, "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " (Case ISNULL(POHdr.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " (Case ISNULL(POHdr.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            Else
                strSql &= " ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' " & _
                    "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') As TeamMode, "
            End If

            strSql &= " ISNULL(um.UserName,'') As recUserName, 0 as recDirty " & _
                " From POHdr " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join UserMaster teamCO On teamCO.pUserID = team.CoUserID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Left Join AssoDepartment aDept On aDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
                " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                " Left Join GenMst GenPOLvl On GenPOLvl.pGenRowID = POHdr.POLevelID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = PoHDr.DeptID " & _
                " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = POHdr.POCancelReasonID " & _
                " Where 1=1 "

            If strList <> "" Then strSql &= " And " & strList

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " And POHdr.CustomerID = '" & Trim(CommonFxn.User.ContactID) & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And POHdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And POHdr.MerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            End If


            ' -- Quick Search ----------------------------------------
            If Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0 Then
                strValue = Trim(arrParamString(46))
                strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " /* Or POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                    "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                    "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                    "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                    "           Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                    "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                    "           Where POItemHdr.POID = POHdr.pRowID " & _
                    "               And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or ISNULL(gdHdrClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   ) " & _
                    "       ) */ " & _
                    "   ) "
            End If
            ' --------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- PO Types --------------------------------------------
            If Val(arrParamString(22)) > 0 Then
                strSql &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
            If Val(strPOTypes) = 900012 Then
                strSql &= " And Convert(int, POHdr.POType) > 50 "
                If Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then
                    strSql &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("POTypes")) & ") "
                End If
            Else
                strSql &= " And Convert(int, POHdr.POType) < 50 "
                If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
                    strSql &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
                End If
            End If
            ' -- End - PO Types --------------------------------------

            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                    strSql &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 11, 12, 13, 14, 15, 17, 19         ' 11 - Delivery Date; 12 - Confirmed for; 13 - Ex-Factory; 14 - Ext. Delivery Date; 15 - Latest Delivery Date; 17-ETD;19-ship date
                    strValue = IIf(Val(arrParamString(24)) = 19, "POItemHdr.ShipDt", IIf(Val(arrParamString(24)) = 17, "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))", IIf(Val(arrParamString(24)) = 15, "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)", IIf(Val(arrParamString(24)) = 14, "POItemHdr.ExtendedDt", IIf(Val(arrParamString(24)) = 13, "POItemHdr.ExFactory", IIf(Val(arrParamString(24)) = 12, "POItemHdr.ConfirmDelDt", "POItemHdr.DeliveryDt"))))))
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        " Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "   ) "

                Case 16                     ' 16 - Shipment Planned for
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join VesselPOItemDtl vslItm on vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                        "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "   ) "

                Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                    strValue = IIf(Val(arrParamString(24)) = 26, "StartDt", IIf(Val(arrParamString(24)) = 27, "EndDt", "TnAAddDt"))
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And POItemDtl." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "   ) "

                Case 30, 31, 32, 33, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                    strValue = "" : strValue1 = ""
                    If Val(arrParamString(24)) < 50 Then
                        strValue = "EstimatedDt"
                        strValue1 &= " And POTnA.ActualDt is null "
                    Else
                        strValue = "ActualDt"
                    End If

                    If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                        strValue1 &= " And POTnA.ActivityID = 'SYS0000001' "
                    ElseIf InStr("--32--52--", Val(arrParamString(24))) > 0 Then
                        strValue1 &= " And POTnA.ActivityID = 'SYS0000002' "
                    ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                        strValue1 &= " And POTnA.ActivityID = 'SYS0000003' "
                    End If

                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And POTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, POTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strSql &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------
            Select Case Val(arrParamString(26))
                Case 0                  ' 0 - Open or 20 - On Hold
                    strSql &= " And (Convert(int,POHdr.Status) in (0,20) ) "

                Case 20                  ' 20 - Hold
                    strSql &= " And (Convert(int,POHdr.Status) = 20) "

                Case 50                  ' 50 - Cancelled
                    strSql &= " And (Convert(int,POHdr.Status) = 50) "

                Case 65                  ' 65 - Closed
                    strSql &= " And (Convert(int,POHdr.Status) = 65) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- Order Status ----------------------------------------
            ' -- End - Order Status ----------------------------------

            ' -- Order Action ----------------------------------------
            Select Case Val(arrParamString(27))
                Case 44                  ' 44 - POs not Confirmed
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        " Where POItemHdr.POID = POHdr.pRowID And POItemHdr.ConfirmDelDt is Null ) "

                Case 41        ' 41 - T & A not made
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
                        "   ) "

                Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                    strCommentView = " Select cp1.pRowID, cp1.ContextType, cp1.ContextID " & _
                        " From Comment cp1 " & _
                        " Where cp1.ContextType = '51' " & _
                        " UNION " & _
                        " Select cp2.pRowID, cp2.ContextType, POItemHdr.POID as ContextID " & _
                        " From Comment cp2 " & _
                        " Inner Join POItemHdr on POItemHdr.pRowID = cp2.ContextID " & _
                        " Where cp2.ContextType = '52' " & _
                        " UNION " & _
                        " Select cp3.pRowID, cp3.ContextType, POItemHdr.POID as ContextID " & _
                        " From Comment cp3 " & _
                        " Inner Join POTnA on POTnA.pRowID = cp3.ContextID " & _
                        " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                        " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        " Where cp3.ContextType = '41' "

                    strSql &= " And (Select Count(*) from (" & strCommentView & ") c1 " & _
                        "               Where c1.ContextID = POHdr.pRowID "
                    If Val(arrParamString(27)) = 31 Then
                        strSql &= " /* Comment Not Read by User */ " & _
                            " And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                            "                           Where cl1.CommentHdrID = c1.pRowID " & _
                            "                               And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                            " /* Comment have No Attention or Me as Attention */ " & _
                            " And ( " & _
                            " 	        ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
                            "       OR " & _
                            " 	        ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & CommonFxn.User.ID & "') ) " & _
                            "      ) "
                    End If
                    strSql &= "           ) > 0 "

                Case 51, 52, 53, 56                     ' 50 - Any Activity; 51 - Inline; 52 - Mid; 53 - Final; 56 - Activity Not done
                    If InStr("--31--51--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                    ElseIf InStr("--32--52--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                    ElseIf InStr("--33--53--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                    Else
                        strValue1 = ""
                    End If

                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And POTnA.ActualDt is null " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case 61, 62, 63, 66                    ' 61 - Invoice not made; 62 - Invoice made, but MR Approval pending; 63 - Invoice not Ready; 66 - Invoice Ready, but not Loaded
                    strValue = "" : strValue1 = ""
                    If Val(arrParamString(27)) = 62 Then            ' 62 - Invoice made, but MR Approval pending
                        strValue = " And inv.MRApproval is null "
                    ElseIf Val(arrParamString(27)) = 63 Then        ' 63 - Invoice not Ready
                        strValue = " And invH.Status <> '20' "
                    ElseIf Val(arrParamString(27)) = 66 Then        ' 66 - Invoice Ready, but not Loaded 
                        strValue = " And invH.Status = '20' And invH.AWBNo is null "
                    End If
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "               Where POItemHdr.POID = POHdr.pRowID " & _
                        "                   And POItemHdr.pRowID " & IIf(Val(arrParamString(27)) = 61, "not", "") & " in " & _
                        "                       ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                        "                               Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status <> '50' " & _
                        "                               Where inv.POItemHdrID = POItemHdr.pRowID " & strValue & " ) " & _
                        "           ) "

                Case 71, 79             ' 71 - Invoice Loaded, but not Shipped; 79 - Invoice Shipped
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "               Where POItemHdr.POID = POHdr.pRowID " & _
                        "                   And POItemHdr.pRowID in " & _
                        "                       ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                        "                               Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status = '20' " & _
                        "                               Inner Join VesselAWBDtl awb on awb.pRowID = invH.AWBNo " & _
                        "                               Inner Join VesselHeader vsl on vsl.pRowID = awb.VesselHdrID " & _
                        "                               Where inv.POItemHdrID = POItemHdr.pRowID " & _
                        "                                   And vsl.ActETD is " & IIf(Val(arrParamString(27)) = 79, "not", "") & " null  ) " & _
                        "           ) "

                Case 78        ' 78 - Intial Consolidation not done
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And POItemHdr.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "                   Where vslItm.POItemHdrRowID = POItemHdr.pRowID) " & _
                        "   ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- Color Code ------------------------------------------
            If Val(arrParamString(28)) > 0 Then
                strSql &= " And POHdr.ColorID = " & (Val(arrParamString(28)) - 1) & " "
            End If
            ' -- End - Color Code ------------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(29)) <> "" Then
                strSql &= " And POHdr.POLevelID = '" & Trim(arrParamString(29)) & "' "
            End If
            ' -- End - PO Level --------------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 12             ' 12 - Customer
                        strSql &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 13             ' 13 - Vendor
                        strSql &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 14             ' 14 - Team
                        strSql &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 21             ' 21 - Item
                        strSql &= " And (POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                            "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                            "           Where POItemHdr.POID = POHdr.pRowID " & _
                            "               And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdHdrClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "       ) " & _
                            "   ) "
                    Case 22             ' 22 - Voyage
                        strSql &= " And (POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "           Inner Join GenMst GenShipM on GenShipM.pGenRowID = POItemHdr.ShipModeID " & _
                            "           Inner Join GenMst GenPortL on GenPortL.pGenRowID = POItemHdr.PortOfLoadingID " & _
                            "           Inner Join GenMst GenPortD on GenPortD.pGenRowID = POItemHdr.PortOfDischargeID " & _
                            "           Where POItemHdr.POID = POHdr.pRowID " & _
                            "               And ( POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenShipM.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenShipM.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortL.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortL.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortD.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortD.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "       ) " & _
                            "   ) "

                    Case Else           ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            If Trim(arrParamString(81)) <> "" Then strSql &= " And POHdr.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            If Trim(arrParamString(83)) <> "" Then strSql &= " And POHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            If Trim(arrParamString(84)) <> "" Then strSql &= " And POHdr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            If Trim(arrParamString(85)) <> "" Then strSql &= " And POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

            ' Vendor; Vendor Contact; Vendor Country
            If Trim(arrParamString(82)) <> "" Then strSql &= " And POHdr.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            If Trim(arrParamString(86)) <> "" Then strSql &= " And POHdr.MerchID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
            If Trim(arrParamString(87)) <> "" Then strSql &= " And POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & " ) "

            ' Product Category
            If Trim(arrParamString(88)) <> "" Then strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where POItemHdr.POID = POHdr.pRowID " & _
                "   And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & " ) "

            ' Product
            If Trim(arrParamString(89)) <> "" Then strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where POItemHdr.POID = POHdr.pRowID " & _
                "   And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ") ") & " ) "

            ' Team; MR; QR; LR; QPA
            If Trim(arrParamString(90)) <> "" Then strSql &= " And POHdr.TeamID  " & IIf(InStr(Trim(LCase(arrParamString(90))), "null") > 0, " is null ", "in(" & Trim(arrParamString(90)) & ")")
            If Trim(arrParamString(91)) <> "" Then strSql &= " And POHdr.MRTeam " & IIf(InStr(Trim(LCase(arrParamString(91))), "null") > 0, " is null ", "in(" & Trim(arrParamString(91)) & ")")
            If Trim(arrParamString(92)) <> "" Then strSql &= " And POHdr.QRID " & IIf(InStr(Trim(LCase(arrParamString(92))), "null") > 0, " is null ", "in(" & Trim(arrParamString(92)) & ")")
            If Trim(arrParamString(93)) <> "" Then strSql &= " And POHdr.LRID " & IIf(InStr(Trim(LCase(arrParamString(93))), "null") > 0, " is null ", "in(" & Trim(arrParamString(93)) & ")")
            If Trim(arrParamString(94)) <> "" Then strSql &= " And POHdr.QPAID " & IIf(InStr(Trim(LCase(arrParamString(94))), "null") > 0, " is null ", "in(" & Trim(arrParamString(94)) & ")")

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            If Trim(arrParamString(95)) <> "" Then strSql &= " And POHdr.SeasonID  " & IIf(InStr(Trim(LCase(arrParamString(95))), "null") > 0, " is null ", "in(" & Trim(arrParamString(95)) & ")")
            If Trim(arrParamString(96)) <> "" Then strSql &= " And POHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(96))), "null") > 0, " is null ", "in(" & Trim(arrParamString(96)) & ")")
            If Trim(arrParamString(97)) <> "" Then strSql &= " And POHdr.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(97))), "null") > 0, " is null ", "in(" & Trim(arrParamString(97)) & ")")
            If Trim(arrParamString(98)) <> "" Then strSql &= " And POHdr.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(98))), "null") > 0, " is null ", "in(" & Trim(arrParamString(98)) & ")")
            If Trim(arrParamString(99)) <> "" Then strSql &= " And POHdr.ShipmentTerms " & IIf(InStr(Trim(LCase(arrParamString(99))), "null") > 0, " is null ", "in(" & Trim(arrParamString(99)) & ")")

            ' Ship Via
            If Trim(arrParamString(100)) <> "" Then strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Where POItemHdr.POID = POHdr.pRowID " & _
                "   And POItemHdr.ShipModeID " & IIf(InStr(Trim(LCase(arrParamString(100))), "null") > 0, " is null ", "in(" & Trim(arrParamString(100)) & ") ") & " ) "

            ' Port of Loading
            If Trim(arrParamString(101)) <> "" Then strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Where POItemHdr.POID = POHdr.pRowID " & _
                "   And POItemHdr.PortOfLoadingID " & IIf(InStr(Trim(LCase(arrParamString(101))), "null") > 0, " is null ", "in(" & Trim(arrParamString(101)) & ") ") & " ) "

            ' Port of Discharge
            If Trim(arrParamString(102)) <> "" Then strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Where POItemHdr.POID = POHdr.pRowID " & _
                "   And POItemHdr.PortOfDischargeID " & IIf(InStr(Trim(LCase(arrParamString(102))), "null") > 0, " is null ", "in(" & Trim(arrParamString(102)) & ") ") & " ) "
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            strSql = "select tbl.* from (" & strSql & ") tbl Where tbl.TeamMode >=0 " & _
                " Order By tbl.Season, tbl.Customer, tbl.Vendor, Tbl.BuyerPONo,Tbl.IIPoNo, Tbl.pRowID  "
            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020"), 2, 0)

        End Function
#End Region
        Public Sub Filltree()
            'Dim key, pkey, xstring, lastadded As String
            Dim intLoop As Integer
            Dim strGroupID0, strGroupDs0, strKey0, strGroupID1, strGroupDs1, strKey1, _
                strGroupID2, strGroupDs2, strKey2, strGroupID3, strGroupDs3, strKey3, strParam, strStatus As String

            ' ---------------- Add Root Node -----------------------------------------------------------
            Response.Write("foldersTree=gFld('" & Replace(strPOTypesDescr, "'", "&#039;") & "', '');" & vbNewLine)
            Response.Write("foldersTree.treeID='SR';" & vbNewLine)
            ' ------------------------------------------------------------------------------------------
            '  Exit Sub
            intLoop = 0
            Do While intLoop < dtDtl.Rows.Count     ' All Seasons
                strGroupID0 = Trim(dtDtl.Rows(intLoop).Item("SeasonID"))
                strGroupDs0 = Trim(dtDtl.Rows(intLoop).Item("Season"))
                strKey0 = Trim(strGroupID0) & "X"
                strParam = "javascript:LoadRight" & strGroupID0 & ")"
                Response.Write("L0" & strKey0 & "=insFld( foldersTree, gFld('" & Replace(strGroupDs0, "'", "") & "',''), 1 ,'" & strParam & "');" & Chr(13))

                While intLoop < dtDtl.Rows.Count            ' One Season All Customer
                    If strGroupID0 <> Trim(dtDtl.Rows(intLoop).Item("SeasonID")) Then Exit While

                    strGroupID1 = Trim(dtDtl.Rows(intLoop).Item("CustomerID"))
                    strGroupDs1 = Trim(dtDtl.Rows(intLoop).Item("Customer"))
                    strKey1 = strGroupID0 & "X" & strGroupID1
                    strParam = "javascript:LoadRight" & strGroupID1 & ")"
                    Response.Write("L1" & strKey1 & "=insFld(L0" & strKey0 & ", gFld('" & Replace(strGroupDs1, "'", "&#39;") & "','' )," & 1 & ",'" & strParam & "');" & Chr(13))

                    Do While intLoop < dtDtl.Rows.Count            ' One Season One Customer All Vendor
                        If strGroupID0 <> Trim(dtDtl.Rows(intLoop).Item("SeasonID")) _
                                Or strGroupID1 <> Trim(dtDtl.Rows(intLoop).Item("CustomerID")) Then Exit Do

                        strGroupID2 = Trim(dtDtl.Rows(intLoop).Item("VendorID"))
                        strGroupDs2 = Trim(dtDtl.Rows(intLoop).Item("Vendor"))
                        strKey2 = strGroupID0 & "X" & strGroupID1 & "X" & strGroupID2
                        strParam = "javascript:LoadRight" & strGroupID2 & ")"
                        Response.Write("L2" & strKey2 & "=insFld(L1" & strKey1 & ", gFld('" & Replace(strGroupDs2, "'", "&#39;") & "','' )," & 1 & ",'" & strParam & "');" & Chr(13))

                        While intLoop < dtDtl.Rows.Count            ' One Season One Customer One Vendor All Styles
                            If strGroupID0 <> Trim(dtDtl.Rows(intLoop).Item("SeasonID")) _
                                    Or strGroupID1 <> Trim(dtDtl.Rows(intLoop).Item("CustomerID")) _
                                    Or strGroupID2 <> Trim(dtDtl.Rows(intLoop).Item("VendorID")) Then Exit While

                            strGroupID3 = Trim(dtDtl.Rows(intLoop).Item("pRowID"))
                            If Trim(dtDtl.Rows(intLoop).Item("BuyerPONo")) <> "" Then
                                strGroupDs3 = Trim(dtDtl.Rows(intLoop).Item("BuyerPONo"))
                            Else
                                strGroupDs3 = Trim(dtDtl.Rows(intLoop).Item("IIPoNo"))
                            End If

                            strKey3 = strGroupID0 & "X" & strGroupID1 & "X" & strGroupID2 & "X" & strGroupID3
                            strParam = "" ' "javascript:OpenSRE(" & intLoop & ",0)"
                            strStatus = ""
                            ' Response.Write("L3" & strKey3 & "=insFld(L2" & strKey2 & ", gFld('" & Replace(strGroupDs3, "'", "&#39;") & "','' )," & 1 & ",'" & strParam & "');" & Chr(13))
                            If Val(dtDtl.Rows(intLoop).Item("Status")) = 0 Then
                                strStatus = "Open"
                            ElseIf Val(dtDtl.Rows(intLoop).Item("Status")) = 20 Then
                                strStatus = "Hold"
                            ElseIf Val(dtDtl.Rows(intLoop).Item("Status")) = 50 Then
                                strStatus = "Cancel"
                            ElseIf Val(dtDtl.Rows(intLoop).Item("Status")) = 65 Then
                                strStatus = "Closed"
                            ElseIf Not IsDBNull(dtDtl.Rows(intLoop).Item("BuyerPODt")) Then
                                strStatus = "PO Date: " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(intLoop).Item("BuyerPODt"), intDtFormat) & ""
                            End If

                            Response.Write("insDoc(L2" & strKey2 & ", gLnk('S','" & Replace("<a href=javascript:OpenSRE(" & intLoop & ",0)>" & strGroupDs3, "'", "&#39;") & IIf(Trim(strStatus) = "", "", " <sup>" & strStatus & "</sup>") & "</a>" _
                                & "&nbsp;" _
                                & "<input type=hidden name=hdSRIDs id=hdSRIDs value=" & Chr(34) & strGroupID3 & Chr(34) & ">','" & strParam & "'));" & Chr(13))

                            Do While intLoop < dtDtl.Rows.Count            ' One Season One Customer One Vendor One Styles
                                If strGroupID0 <> Trim(dtDtl.Rows(intLoop).Item("SeasonID")) _
                                        Or strGroupID1 <> Trim(dtDtl.Rows(intLoop).Item("CustomerID")) _
                                        Or strGroupID2 <> Trim(dtDtl.Rows(intLoop).Item("VendorID")) _
                                        Or strGroupID3 <> Trim(dtDtl.Rows(intLoop).Item("pRowID")) Then Exit Do

                                intLoop += 1
                            Loop            ' End - One Season One Customer One Vendor One Styles
                        End While            ' End - One Season One Customer One Vendor All Styles
                    Loop           ' End - One Season One Customer All Vendor
                End While            ' End - One Season All Customer

            Loop        ' End - All Seasons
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
            sbScript.Append(" InitJS('PO', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
