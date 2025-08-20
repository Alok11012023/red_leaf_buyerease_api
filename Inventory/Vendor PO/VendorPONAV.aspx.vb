Imports C1.Web.UI.Controls.C1Menu

Namespace BuyerEaseBH
    Partial Class VendorPONAV
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtHdr, dtDtlHdr, dtRMaterial, dtMaterialProcess, dtMaterial_Inp, dtMaterial_Out As DataTable
        '
        Public sbPageScript, strOptionID, strStyleID, strVPOID, strPOTypes, strPOTypesDescr, strParamString, strUserID, strParamText, arrParamString(), strMRPID As String
        Public strCaptionTempPONo, strCaptionBuyerPO, strCaptionConfigPrefix, sValue, strLoggedInQPAID, strSql As String
        Public strRemoveStatus, strCboValue, strPOView, strCaptionMainID As String
        Public intDtFormat, intMode, intLoadUserSelection, intPOMode, intItemHotStatusRule As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnAdd, blnEdit, blnApprove, blnHold, blnDelete, blnClose, blnCancel, blnView, blnShowCommercialInfo, IsPOApprovalEnabled, blnCanPlanOnHoliday, blnDelvDateExceeded As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(VendorPONAV))

            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            strPOTypes = Trim(Request("POTypeID"))
            strVPOID = Trim(Request("POTypeID"))
            strMRPID = Trim(Request("MRPID"))
            intPOMode = Val(Request("POMode"))
            strParamString = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strParamText = FrontObject.FixURL(Trim(Request("ParamText")))
            If Not Page.IsPostBack Then txtSearch.Value = FrontObject.FixURL(Trim(Request("QuickSearchValue")))
            intLoadUserSelection = Val(Request("LoadUserSelection"))
            blnDelvDateExceeded = Request("IsDelvDtExceeded") = 1
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0
            intItemHotStatusRule = Val(CommonFxn.GetValidationValue(10))


            strPOView = "POView"

            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            'Set Caption String -----------------------------------------
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnHold = blnApprove : If Not blnHold Then blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024")
            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")
            'Set Caption String -----------------------------------------

            If strVPOID = "01" Then strCaptionMainID = "32" Else If strVPOID = "11" Then strCaptionMainID = "34" _
            Else If strVPOID = "31" Then strCaptionMainID = "36" Else strCaptionMainID = "38"

            strPOTypesDescr = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strCaptionMainID & "~01")

            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
            strCaptionTempPONo = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypes) = 900012, "72~31~31", "72~21~21")))
            strCaptionBuyerPO = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16"))
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & strCaptionMainID & "~08")) > 0
            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            ' -- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("VPOID_" & strVPOID, strParamText)
            strStyleID = Trim(Request("hdStyleID"))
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
            ' --------------------------------------------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            'Fill Gridview Detail By Deepak 01 Oct,14
            If Not FillData() Then Exit Sub
            'Fill Gridview Detail By Deepak 01 Oct,14

            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))
            strLoggedInQPAID = FrontObject.RetrieveInfo("SubTeamHdr", "HeadUserID = '" & CommonFxn.User.ID & "' And CONVERT(INT, UserType) = 4 AND recEnable = 1", "pRowID", True, "pRowID Desc")


            ErrorCode2Msg()

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

        End Sub


        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            btnView.Visible = intPOMode = 0
            btnView.Value = IIf(CommonFxn.User.UserPreferences.Item(strPOView) = 1, "Classic", "Hierarchial")
            txtSearch.Visible = CommonFxn.User.UserPreferences.Item(strPOView) = 0 Or intPOMode > 0
            If CommonFxn.User.UserPreferences.Item(strPOView) = 0 Or intPOMode > 0 Then
                btnSearchGo.Style.Add("visibility", "")
            Else
                btnSearchGo.Style.Add("visibility", "hidden")
            End If

            BuildPOReportMenu()
            BuildClientSideScript()
        End Sub

        Private Sub BuildPOReportMenu()
            mnuPOReports.DisplayVisible = False
            If intPOMode = 2 Then Exit Sub

            mnuPOReports.Items.Clear()
            Dim c1MenuItem As New C1MenuItem
            Dim btnCaption, JsAddVPO As String
            JsAddVPO = "javascript:jsCallMasterForm(" & Chr(34) & "VPO_ENT" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & strVPOID & Chr(34) & "," & Chr(34) & "1" & Chr(34) & "," & Chr(34) & strCaptionMainID & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")"
            btnCaption = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strCaptionMainID & "~16")
            ' --- Build Menu --------------------------------------------------------------
            If blnAdd Then
                c1MenuItem = FrontObject.CreateC1MenuItem(98, "Add New " & btnCaption & "", JsAddVPO)
                mnuPOReports.Items.Add(c1MenuItem) : mnuPOReports.Items(mnuPOReports.Items.Count - 1).DisplayVisible = blnAdd
                mnuPOReports.Items.Add(c1MenuItem)
            End If




            ' --- Build Menu --------------------------------------------------------------
            c1MenuItem = FrontObject.CreateC1MenuItem(100, "Bulk Update", "")
            mnuPOReports.Items.Add(c1MenuItem)
            If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 1, "Ready", "javascript:BulkAction(20,'READY') ")
            If blnApprove And IsPOApprovalEnabled Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 2, "Approve", "javascript:BulkAction(70,'APPROVE') ")
            If blnEdit Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 2, "Cancel", "javascript:BulkAction(50,'CANCEL') ")
            If blnClose Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 3, "Close", "javascript:BulkAction(65,'CLOSE') ")
            'If blnDelete Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 4, "Delete", "javascript:BulkAction(93,'DELETE') ")

            ' -----------------------------------------------------------------------------

            ' ==========================================================================================================
            mnuPOReports.DisplayVisible = mnuPOReports.Items.Count > 0
            mnuPOReports.ClickToOpen = CBool(CommonFxn.User.ScreenType)

        End Sub

        Protected Sub btnView_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnView.ServerClick
            ' --- Set User Preferences -------------------------------------------------
            FrontObject.SetCollection(CommonFxn.User.UserPreferences, IIf(CommonFxn.User.UserPreferences.Item(strPOView) = 1, 0, 1), strPOView)
            CommonFxn.ExecuteQuery("Update UserMaster set POView" & IIf(Val(strPOTypes) = 900012, "12", "") & " = " & CommonFxn.User.UserPreferences.Item(strPOView) & " Where pUserID = '" & CommonFxn.User.ID & "' ")
            ' --------------------------------------------------------------------------

        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick, btnRefresh.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0

        End Sub
#End Region

#Region " Fill Data "
        'FillGrid For Excute on RunTime Or Common Function By Deepak 18 Oct,2014
        'FillData For Fill Data in DataTable By Deepak 18 Oct,2014
        'FillGridList For Fill Header Data in Grid  By Deepak 18 Oct,2014
        'Fill_Material For Fill Material Detail in Grid  By Deepak 18 Oct,2014
        'Fill_MaterialProcess For Fill Material Process in Grid  By Deepak 18 Oct,2014
        Public Sub FillGrid()
            If IsNothing(dtHdr) Then Exit Sub
            If dtHdr.Rows.Count < 1 Then Exit Sub
            FillGridList()
        End Sub

        Private Function FillData(Optional ByVal strList As String = "") As Boolean
            Dim strSql, strValue As String

            strSql = "Select ROW_NUMBER() OVER(ORDER BY VPO.pRowID DESC) AS RowNumber,VPO.pRowID,VPO.VPOTypeID,VPO.Status,VPO.IIVPONo,Isnull(VPO.MRTeam,'') As MRTeam,Isnull(VPO.TeamID,'') As TeamID,VPO.recAddDt,Isnull(VPO.CompanyID,'') As CompanyID,Isnull(VPO.VendorID,'') As VendorID," & _
            "Isnull(Co.DisplayName,'') As Company,VPODate,DelvDate,Isnull(DelvPlace,'') As DelvPlace,Isnull(PUnit.MainDescr,'') As DPlace,VendorContact,(Select Count(*) from Enclosures e1 Where e1.ContextType = '87' And e1.ContextID = VPO.pRowID) As EnclCount, "
            strSql &= " Isnull(VPO.PActivity,'') As PActivityID,Isnull(Activity.MainDescr,'') As PActivityName,Isnull(VPO.ItemAddOnInfo,'') As AddOnInfo,Isnull(VPO.ItemID,'') As ItemID,Isnull(Left(Style.ItemNo,2) + Convert(varchar,Convert(int,Substring(Style.ItemNo,3,8))),'') As ItemName,Isnull(LTRIM(RTRIM(Style.ItemDescr)),'') As ItemDescr, "
            strSql &= IIf(strVPOID = "36", "Isnull(Ven.MainDescr,'') As Vendor", "Isnull(Ven.DisplayName,'') As Vendor")

            strSql &= " from VPOHdr VPO Left JOIN AssoHeader Co On Co.pRowID = VPO.CompanyID"

            strSql &= " Left Join GenMst PUnit On PUnit.pGenRowID = VPo.DelvPlace "

            strSql &= " Left Join GenMst Activity on Activity.pGenRowID=VPO.PActivity And Activity.GenID = '045' And Activity.numVal3 = 3 " 'Activity Join In Case 31 And 36 VPO Type
            strSql &= " Left Join ItemMst Style on Style.pRowID=VPO.ItemID " 'Item Join In Case 31 And 36 VPO Type

            strSql &= IIf(strVPOID = "36", " Left JOIN GenMst Ven On Ven.pGenRowID = VPO.VendorID And Ven.GenID='445' And Ven.numVal3=1", " Left JOIN AssoHeader Ven On Ven.pRowID = VPO.VendorID")

            strSql &= " Where VPO.recEnable=1 And VPOTypeID=" & strVPOID

            If Trim(strMRPID) <> "" Then
                strSql &= " And VPO.pRowID in ("
                If strVPOID = "01" OrElse strVPOID = "11" Then
                    strSql &= " Select Distinct DTL.VPOHdrID " & _
                        " From POMRPCostSheet CS " & _
                        " Inner Join VPOMRPRef Ref On Ref.MRPCostSheetID = CS.pRowID " & _
                        " Inner Join VPOItemDtl DTL On DTL.pRowID = Ref.VPOItemDtlID " & _
                        " Inner Join VPOHdr VPO1 On VPO1.pRowID = DTL.VPOHdrID And VPO1.VPOTypeID = '" & strVPOID & "'" & _
                        " Where CS.POMRPHDRID = '" & Trim(strMRPID) & "'"
                ElseIf strVPOID = "31" OrElse strVPOID = "36" Then
                    strSql &= " Select Distinct Ref.VPOHdrID " & _
                        " From POMRPCostSheet CS " & _
                        " Inner Join VPOMRPRef Ref On Ref.MRPCostSheetID = CS.pRowID " & _
                        " Inner Join VPOHdr VPO1 On VPO1.pRowID = Ref.VPOHdrID And VPO1.VPOTypeID = '" & strVPOID & "'" & _
                        " Where CS.POMRPHDRID = '" & Trim(strMRPID) & "'"
                End If
                strSql &= ") "
            End If

            '' Added By Vinay Rai ---------04-Aug-2015
            If blnDelvDateExceeded Then
                strSql &= "and  VPO.DelvDate Is not null and VPO.Delvdate<=getdate() and VPO.Status not in (65,50)"
                If strVPOID = "11" Then
                    strSql &= " And VPO.pRowID not in ( " & _
                        "                               Select Distinct VPOHDRID " & _
                        "                               From VPOItemDtl dtl " & _
                        "                               Where dtl.VPOHDRID = VPO.pRowID And dtl.recEnable = 1 " & _
                        "                               And dtl.pRowID in (Select CPDTL.VPOItemDtlID From ChallanPODtl CPDTL " & _
                        "					                                Inner Join ChallanDTL CDTL on CDTL.pRowID=CPDTL.ChallanDTLID" & _
                        "					                                Inner Join ChallanHdr CHDR on CHDR.pRowID=CDTL.ChallanHdrID" & _
                        "					                                Where CPDTL.recEnable=1 And CHDR.TrxType=13 And CHDR.NumVal1=0 And CHDR.Status=70" & _
                        "					                                And Isnull(CPDTL.AcceptedQty,0) >0 And CPDTL.VPOItemDtlID = dtl.pRowID" & _
                        "				                                    )	" & _
                        "                               ) "
                ElseIf strVPOID = "31" Then
                    strSql &= " And VPO.pRowID not in ( " & _
                        "                               Select Distinct Ref.VPOHdrID from VPOOutputMaterialDtl VOut " & _
                        "                               Inner Join VPOMRPRef Ref on Ref.pRowID=VOut.VPOMRPRefID " & _
                        "                               Where Ref.VPOHdID=VPO.pRowID And Ref.recEnable=1 And VOut.recEnable=1" & _
                        "                               And VOut.pRowID in (" & _
                        "		                                    Select CPDTL.VPOInputItemDtlID" & _
                        "		                                    From ChallanPODtl CPDTL" & _
                        "		                                    Inner Join ChallanDTL CDTL on CDTL.pRowID=CPDTL.ChallanDTLID" & _
                        "		                                    Inner Join ChallanHdr CHDR on CHDR.pRowID=CDTL.ChallanHdrID" & _
                        "                                           Where(CPDTL.recEnable = 1 And CHDR.TrxType = 31 And CHDR.NumVal1 = 1 And CHDR.Status = 70)" & _
                        "											And CPDTL.VPOInputItemDtlID = VOut.pRowID And Isnull(CPDTL.AcceptedQty,0) > 0" & _
                        "												)" & _
                        "							  )"
                End If
            End If
            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "") Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                If Val(arrParamString(30)) = 0 Then
                    strSql &= " And (VPO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or VPO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        " Or ISNULL(Co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or VPO.IIVPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' "
                    strSql &= IIf(strVPOID = 36, "Or ISNULL(Ven.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' ) ", "Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' )")
                ElseIf Val(arrParamString(30)) = 1 Then
                    strSql &= " And VPO.pRowID in ("
                    If strVPOID = "01" OrElse strVPOID = "11" Then
                        strSql &= " Select Distinct DTL.VPOHdrID " & _
                            " From POMRPCostSheet CS " & _
                            " Inner Join VPOMRPRef Ref On Ref.MRPCostSheetID = CS.pRowID " & _
                            " Inner Join VPOItemDtl DTL On DTL.pRowID = Ref.VPOItemDtlID " & _
                            " Inner Join VPOHdr VPO1 On VPO1.pRowID = DTL.VPOHdrID And VPO1.VPOTypeID = '" & strVPOID & "'" & _
                            " Where dbo.RemoveZero(CS.POMRPHDRID,3) like '%" & Replace(FrontObject.removeZeros(Trim(strValue), 3), "'", "''") & "%' "
                    ElseIf strVPOID = "31" OrElse strVPOID = "36" Then
                        strSql &= " Select Distinct Ref.VPOHdrID " & _
                            " From POMRPCostSheet CS " & _
                            " Inner Join VPOMRPRef Ref On Ref.MRPCostSheetID = CS.pRowID " & _
                            " Inner Join VPOHdr VPO1 On VPO1.pRowID = Ref.VPOHdrID And VPO1.VPOTypeID = '" & strVPOID & "'" & _
                            " Where dbo.RemoveZero(CS.POMRPHDRID,3) like '%" & Replace(FrontObject.removeZeros(Trim(strValue), 3), "'", "''") & "%' "
                    End If
                    strSql &= ") "
                End If
            End If



            ' == Advance Search Start=======================================================By Deepak(6 Oct 2014)
            'Company Start
            If Trim(arrParamString(23)) <> "" Then strSql &= " And VPO.CompanyID = '" & Trim(arrParamString(23)) & "' "
            'Company End
            'Period Start
            If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
                Select Case Val(arrParamString(24))
                    Case 16, 21, 99, 98
                        strValue = IIf(Val(arrParamString(24)) = 16, "VPODate", IIf(Val(arrParamString(24)) = 21, "DelvDate", IIf(Val(arrParamString(24)) = 98, "recDt", "recAddDt")))
                        strSql &= " And VPO." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                           " And DateAdd(d, -1, VPO." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End Select
            End If
            'Period End

            'VPO Status Start
            If Not arrParamString(26) Is Nothing Then
                Select Case Val(arrParamString(26))
                    Case 0, 20, 50, 65, 70
                        strValue = arrParamString(26)
                        strSql &= " And VPO.Status=" & strValue & " "
                End Select
            End If

            'VPO Status End

            'PONO Start
            If Trim(arrParamString(47)) <> "" Then
                strValue = Trim(arrParamString(47))
                strSql &= " And (VPO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or VPO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or VPO.IIVPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            'PONO End

            'Vendor Start
            If Trim(arrParamString(82)) <> "" Then
                strValue = Trim(arrParamString(82))
                strSql &= " And VPO.VendorID=" & strValue & " "
            End If
            'Vendor End
            ' == Advance Search End=========================================================By Deepak(6 Oct 2014)


            'Paging Area Start==By Deepak(6 Oct 2014)
            strSql = " WITH ROW_TABLE AS (" & strSql & ") " & _
               "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
               "   FROM ROW_TABLE " & _
               "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
               "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
               "   ORDER BY RowNumber  "
            'Paging Area End==By Deepak(6 Oct 2014)

            'Input & Output Material And Process Only Processor Purchase Order
            If ("_01_11_").IndexOf(strVPOID) > 0 Then
                strSql &= "          " & Chr(253) & "            "
                strSql &= "Select Row_Number() Over (Order By Dtl.pRowID) As SNo,Dtl.VPOItemDtlID,Dtl.pRowID,Dtl.VPOHdrID,Isnull(Dtl.ItemID,'') As ItemID,Isnull(Dtl.Unit,'') As Unit,Isnull(Dtl.PurUnit,'') As PurUnit,Dtl.QtySet,Isnull(Dtl.ItemPrice,0) As ItemPrice,Isnull(Dtl.OrderQty,0) As OrderQty,Dtl.Status,Dtl.recEnable,Isnull(Chl.PhysicalQty,'') As RQty,Chl.StockDt As DelvDate,Isnull(Dtl.TAmount,0) As TAmount, Isnull(Mst.ItemNo,'') As ItemNo,Isnull(Mst.ItemDescr,'') As ItemDescr,Mst.numVal1,Mst.numVal2, Isnull(Dtl.IssueFrom,'') As IssueFrom,Dtl.IssueDate,Isnull(Store.MainDescr,'') As IssuePlace,  Isnull(GMst.MainDescr,'') As CUnit,Isnull(PGMst.MainDescr,'') As PUnit, Isnull(Dtl.ColorID,'') As ColorID,Isnull(Dtl.SizeID,'') As SizeID,Isnull(Color.MainDescr,'') As ColorName,Isnull(Size.MainDescr,'') As SizeName,Isnull(Dtl.DelvPlace,'') As DelvPlace,Dtl.DelvDate,Isnull(DPlace.MainDescr,'') As DPlace,Isnull(IssueQty,0) As  IssueQty  from VPOItemDtl Dtl Left Join VwMaterialMst Mst on Mst.pRowID=Dtl.ItemID "
                strSql &= " Left Join ChallanDtl Chl on Chl.POItemDtlID=Dtl.pRowID"
                strSql &= " Left Join GenMst GMst On GMst.pGenRowID=Dtl.Unit And GMst.GenID='050'  "
                strSql &= " Left Join GenMst PGMst On PGMst.pGenRowID=Dtl.PurUnit And PGMst.GenID='050' "
                strSql &= " Left Join GenMst Store On Store.pGenRowID=Dtl.IssueFrom And Store.GenID='445' "
                strSql &= " Left Join GenMst DPlace On DPlace.pGenRowID=Dtl.DelvPlace And DPlace.GenID='445' "

                strSql &= " Left Join GenMst Color On Color.pGenRowID=Dtl.ColorID And Color.GenID='010' "
                strSql &= "Left Join GenMst Size On Size.pGenRowID=Dtl.SizeID And Size.GenID='025' "
                strSql &= " Where Dtl.recEnable=1  And Dtl.VPOHdrID in (Select pRowID from VPOHdr Where VPOTypeID='" & strVPOID & "' And recEnable=1) "

                If strVPOID = "11" Then
                    strSql &= "          " & Chr(253) & "            "
                    strSql &= "Select RW.VPOItemDtlID,RW.pRowID,RW.RMaterialID As RMat_ID ,Isnull(Mst.ItemDescr,'') As RMat_Name,Isnull(Color.MainDescr,'') As RMat_ColorDs,Isnull(IssueQty,0) As IssueQty "
                    strSql &= " from VPORawMaterial RW "
                    strSql &= " Left Join VwMaterialmst Mst on Mst.pRowID=RW.RMaterialID "
                    strSql &= " Left Join GenMst Color On Color.pGenRowID=RW.ColorID And Color.GenID='010'  Order By RW.SNo "
                    strSql &= "          " & Chr(253) & "            "
                    strSql &= "Select MProc.VPORawMatID,MProc.pRowID,MProc.VPOItemDtlID, SeqNo, ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, Isnull(AddOnInfo,'') As AddOnInfo, Isnull(Rate,0) As Rate, Isnull(WastePage,0) As WastePage, 1 As IsSelected, 0 As recDirty"
                    strSql &= " From VPOItemProcess MProc "
                    strSql &= " Left Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 "
                    strSql &= " Left Join VPOItemDtl Dtl on  Dtl.pRowID=MProc.VPOItemDtlID "
                    strSql &= " Where MProc.recEnable=1 And Dtl.VPOHdrID in (Select pRowID from VPOHdr Where VPOTypeID='" & strVPOID & "' And recEnable=1) "
                End If

            End If
            'Input & Output Material And Process Only Processor Purchase Order


            If ("_31_36_").IndexOf(strVPOID) > 0 Then
                strSql &= "          " & Chr(253) & "            "
                strSql &= "WITH ROW_TABLE_INP AS ( "
                strSql &= "  Select Hdr.pRowID As VPOHdrID,Isnull(Inp.MaterialID,'') As MaterialID,Inp.numval1,Isnull(Sum(Inp.Qty),0) As QTY from VPOInputMaterialDtl Inp "
                strSql &= " Inner Join VPOMRPref Ref on Ref.pRowID=Inp.VPOMRPrefID "
                strSql &= " Inner Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID "
                strSql &= " Where  Hdr.VPOTypeID='" & strVPOID & "' And  Hdr.RecEnable=1 "
                strSql &= " Group By Hdr.pRowID,Inp.MaterialID,Inp.numval1 "
                strSql &= "  ) "
                strSql &= " Select VPOHdrID,MaterialID,QTY,Mat.ItemDescr,Row.numval1,Isnull(GMst.MainDescr,'') As CUnit,Isnull(Mat.ItemDescr,'') As IntroCode   "
                strSql &= " from ROW_TABLE_INP Row "
                strSql &= " Left Join vwMaterialMst Mat on Mat.pRowID=Row.MaterialID "
                strSql &= " Left Join GenMst GMst On GMst.pGenRowID=Mat.PurchUnitID And GMst.GenID='050' "
                strSql &= "Where Row.numval1=0 "
                strSql &= "  Union "
                strSql &= "Select VPOHdrID,MaterialID,Row.QTY,Isnull(LTRIM(RTRIM(Mat.ItemDescr)),'') As ItemDescr,Row.numval1,Isnull(GMst.MainDescr,'') As CUnit,Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As IntroCode  "
                strSql &= " from ROW_TABLE_INP Row "
                strSql &= "  Left Join ItemMst Mat on Mat.pRowID=Row.MaterialID "
                strSql &= " Left Join GenMst GMst On GMst.pGenRowID=Mat.UnitID And GMst.GenID='050' "
                strSql &= " Where Row.numval1=1 "


                strSql &= "          " & Chr(253) & "            "

                strSql &= "  WITH ROW_TABLE_OUT AS ( "
                strSql &= "  Select Hdr.pRowID As 'VPOHdrID',Outp.MaterialID,Sum(Qty) As 'QTY' from VPOOutputMaterialDtl Outp "
                strSql &= "  Inner Join VPOMRPref Ref on Ref.pRowID=Outp.VPOMRPrefID "
                strSql &= " Inner Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID "
                strSql &= "  Where  Hdr.VPOTypeID='" & strVPOID & "' And Hdr.RecEnable=1 "
                strSql &= " Group By Hdr.pRowID,Outp.MaterialID "
                strSql &= "  ) "
                strSql &= " Select VPOHdrID,MaterialID,Row.QTY,Isnull(LTRIM(RTRIM(Mat.ItemDescr)),'') As ItemDescr,Isnull(GMst.MainDescr,'') As CUnit,Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As IntroCode "
                strSql &= " from ROW_TABLE_OUT Row "
                strSql &= " Left Join ItemMst Mat on Mat.pRowID=Row.MaterialID "
                strSql &= " Left Join GenMst GMst On GMst.pGenRowID=Mat.UnitID And GMst.GenID='050' "

            End If


            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) Then Return False

            If Dataset.Tables.Count < 1 Then Return False

            dtHdr = Dataset.Tables(0) 'VPO Header Part'
            If Dataset.Tables.Count > 1 Then dtDtlHdr = Dataset.Tables(1) 'VPO Detail Part'


            If ("_31_36_").IndexOf(strVPOID) > 0 Then
                dtMaterial_Inp = Dataset.Tables(1) 'Input Material
                dtMaterial_Out = Dataset.Tables(2) 'Output Material
            End If


            If strVPOID = "11" Then
                dtRMaterial = Dataset.Tables(2) 'VPO Raw Material Part
                dtMaterialProcess = Dataset.Tables(3) 'VPO Process Part
            End If


            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If Dataset.Tables.Count > 0 Then If Dataset.Tables(0).Rows.Count > 0 Then intTotalPages = Val(Dataset.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14

            Return True

        End Function

        Private Sub FillGridList()

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            'Top Header Start
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='" & IIf(("_01_11_").IndexOf(strVPOID) > 0, "7", "9") & "'>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strCaptionMainID & "~01") & " Details</td>")
            If ("_01_11_").IndexOf(strVPOID) > 0 Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='" & IIf(strVPOID = "01", 4, 8) & "'>Material Details</td>")
            End If

            If ("_31_36_").IndexOf(strVPOID) > 0 Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='4'>Output</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='4'>Input</td>")
            End If

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='2'>Deliveries</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='1'>Select</td>")
            Response.Write("</tr>")


            'Top Header End
            'Header Start
            Response.Write("<tr>")
            Response.Write("<td align='center' valign='middle' colspan='3' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>&nbsp;</td>")


            ' Temporary PO No.
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value=''>")
            Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value=''>")
            Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value=''>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strCaptionMainID & "~" & strCaptionMainID) & "")
            Response.Write("</td>")
            ' Temporary PO No.
            ' PO Date
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value=''>")
            Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value=''>")
            Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value=''>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strCaptionMainID & "~20") & "")
            Response.Write("</td>")
            ' PO Date

            ' Company
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value=''>")
            Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value=''>")
            Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value=''>Company")
            Response.Write("</td>")
            ' Company

            ' Vendor
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value=''>")
            Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value=''>")
            Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value=''> " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strCaptionMainID & "~02") & " ")
            Response.Write("</td>")
            ' Vendor



            If ("_01_11_").IndexOf(strVPOID) > 0 Then
                'Material Detail
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Seq No.</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                Response.Write("Material")
                Response.Write("</td>")
                Response.Write("<td nowrap align='center' colspan='2' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                Response.Write("Order Quantity")
                Response.Write("</td>")
                'Material Detail
                If strVPOID = "11" Then
                    Response.Write("<td nowrap align='center' width='10%' colspan='2' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Issue Material</td>")
                    Response.Write("<td nowrap align='center' width='10%' colspan='2' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Process Detail</td>")
                End If
            End If


         
            If ("_31_36_").IndexOf(strVPOID) > 0 Then
                Response.Write("<td nowrap align='center' width='10%' colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Production Activity</td>")
                Response.Write("<td nowrap align='center' width='10%' colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Item Detail</td>")


                Response.Write("<td nowrap align='center' width='10%' colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite'>S.No</td>")
                Response.Write("<td nowrap align='center' width='10%' colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Item</td>")
                Response.Write("<td nowrap align='center' width='10%' colspan='2' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Ordered Qty</td>")

                Response.Write("<td nowrap align='center' width='10%' colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite'>S.No</td>")
                Response.Write("<td nowrap align='center' width='10%' colspan='1' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Item</td>")
                Response.Write("<td nowrap align='center' width='10%' colspan='2' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Issue Qty</td>")
            End If


            ' Delivery Date

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value=''>")
            Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value=''>")
            Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value=''>")
            Response.Write("Delivery Date</td>")
            ' Delivery Date

            ' Delivery Place
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value=''>")
            Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value=''>")
            Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value=''>")
            Response.Write("Place</td>")

            ' Select
            Response.Write("<td nowrap align='center' width='2%' rowspan='1' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver BorderRightSilver'>")
            Response.Write("<input type='checkbox' name='chkSelectAll' id='chkSelectAll' value='1'  onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
            Response.Write("</td>")





            Response.Write("</tr>")
            'Header Start

            'Data Entry Part Start
            Dim VPOID As String
            Dim strValue, strValue1, strValue2, strAnchorVPOEntry, strToolTip, strItemBody, strVPORef, strJSEncloser As String
            Dim intAllCommentCount, intUnreadCommentCount, intitemrowspan, iCheckbox As Integer
            intitemrowspan = 1 : iCheckbox = 0
            strToolTip = "" : strAnchorVPOEntry = ""
            For j = 0 To dtHdr.Rows.Count - 1
                VPOID = dtHdr.Rows(j).Item("VPOTypeID")
                strVPORef = IIf(Trim(dtHdr.Rows(j).Item("IIVPONo")) <> "", Trim(dtHdr.Rows(j).Item("IIVPONo")), FrontObject.removeZeros(Trim(dtHdr.Rows(j).Item("pRowID")), 3))

                If blnView Then
                    strAnchorVPOEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VPO_ENT" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & strVPOID & Chr(34) & "," & Chr(34) & "2" & Chr(34) & "," & Chr(34) & strCaptionMainID & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(j).Item("pRowID")) & Chr(34) & ")"
                End If


                Response.Write("<tr>")
                'VPO Status
                strValue = FrontObject.VPOStatus(Val(dtHdr.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                strValue2 = FrontObject.VPOStatus(Val(dtHdr.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                Response.Write("<td nowrap  rowspan='" & intitemrowspan & "' align='center' valign='top' class='BorderLeftSilver BorderTopSilver XXSmall'>")
                Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Response.Write("</td>")
                'VPO Status

                ' Comment
                strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," _
                    & Chr(34) & Trim(dtHdr.Rows(j).Item("pRowID")) & Chr(34) & "," _
                    & Chr(34) & "87" & Chr(34) & "," _
                    & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(j).Item("pRowID"), 3) & Chr(34) & "," _
                    & Chr(34) & strCaptionBuyerPO & " No. - " & Replace(Trim(dtHdr.Rows(j).Item("IIVPONo")), "'", "&#39;") & "; " _
                            & strCaptionTempPONo & " - " & Replace(Trim(dtHdr.Rows(j).Item("IIVPONo")), "'", "&#39;") & "; " _
                            & "VPO ID - " & FrontObject.removeZeros(dtHdr.Rows(j).Item("pRowID"), 3) & "; " _
                            & "Customer - " & Replace(Trim(dtHdr.Rows(j).Item("CompanyID")), "'", "&#39;") & "; " _
                            & "Vendor - " & Replace(Trim(dtHdr.Rows(j).Item("VendorID")), "'", "&#39;") & Chr(34) & ")"

                intAllCommentCount = 0 : intUnreadCommentCount = 0
                strValue1 = POFxn.GetCommentIcon("87", Trim(dtHdr.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                Response.Write("<td nowrap  rowspan='" & intitemrowspan & "' align='center' valign='top' class='BorderTopSilver XXSmall'>")
                Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                Response.Write("</td>")


                ' Enclosures Function
                strJSEncloser = "javascript:CallForm(" & Chr(34) & "ENC" & Chr(34) & "," _
                    & Chr(34) & Trim(dtHdr.Rows(j).Item("pRowID")) & Chr(34) & "," _
                    & Chr(34) & "87" & Chr(34) & "," _
                    & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(j).Item("pRowID"), 3) & Chr(34) & "," _
                    & Chr(34) & strCaptionBuyerPO & " No. - " & Replace(Trim(dtHdr.Rows(j).Item("IIVPONo")), "'", "&#39;") & "; " _
                            & strCaptionTempPONo & " - " & Replace(Trim(dtHdr.Rows(j).Item("IIVPONo")), "'", "&#39;") & "; " _
                            & "VPO ID - " & FrontObject.removeZeros(dtHdr.Rows(j).Item("pRowID"), 3) & "; " _
                            & "Customer - " & Replace(Trim(dtHdr.Rows(j).Item("CompanyID")), "'", "&#39;") & "; " _
                            & "Vendor - " & Replace(Trim(dtHdr.Rows(j).Item("VendorID")), "'", "&#39;") & Chr(34) & ")"

                ' Enclosures
                Response.Write("<td nowrap  rowspan='" & intitemrowspan & "' align='center' valign='top' class='BorderTopSilver XXSmall'>")
                If dtHdr.Rows(j).Item("EnclCount") > 0 Then
                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                    strValue2 = Format(dtHdr.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)"
                    Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strJSEncloser & "'>")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")



                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = "VPO ID - " & FrontObject.removeZeros(dtHdr.Rows(j).Item("pRowID"), 3) & "<br />"
                strToolTip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strToolTip = " title='header=[" & Replace(Trim(strVPORef), "'", "&#039;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & FrontObject.VPOStatus(Val(dtHdr.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If

                ' TempVPONo
                Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " rowspan='" & intitemrowspan & "' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & dtHdr.Rows(j).Item("IIVPONo") & "</a>")
                Response.Write("&nbsp;</td>")
                strToolTip = ""

                ' VPO Date
                Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " rowspan='" & intitemrowspan & "' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(j).Item("VPODate")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Company
                Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " rowspan='" & intitemrowspan & "' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dtHdr.Rows(j).Item("Company")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Vendor
                Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " rowspan='" & intitemrowspan & "' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dtHdr.Rows(j).Item("Vendor")) & "</a>")
                Response.Write("&nbsp;</td>")


                'Material,Base Material,Material Process then Execute By Deepak 20 Oct,14
                Dim MaterialRowSpan, iDelvPart As Integer
                MaterialRowSpan = 1
                If ("_11_01_").IndexOf(strVPOID) > 0 Then
                    iDelvPart = 0
                    Fill_Material(Trim(dtHdr.Rows(j).Item("pRowID")), strAnchorVPOEntry, j, iCheckbox, iDelvPart)
                End If
                'Material,Base Material,Material Process then Execute By Deepak 20 Oct,14


                If ("_31_36_").IndexOf(strVPOID) > 0 Then
                    iDelvPart = 0
                    Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " rowspan='" & intitemrowspan & "' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dtHdr.Rows(j).Item("PActivityName")) & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " rowspan='" & intitemrowspan & "' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dtHdr.Rows(j).Item("ItemName")) & "</a>")
                    Response.Write("&nbsp;</td>")
                    MaterialRowSpan = 0
                    Fill_InputOutputMaterial(Trim(dtHdr.Rows(j).Item("pRowID")), strAnchorVPOEntry, j, iCheckbox, iDelvPart)

                End If

                'Delv Date

                If iDelvPart = 0 Then
                    Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " rowspan='" & intitemrowspan & "' align='center' valign='top'  class='BorderTopSilver BorderLeft XXSmall' >")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(j).Item("DelvDate")) & "</a>")
                    Response.Write("&nbsp;</td>")
                    'Delv Place
                    Response.Write("<td  style='word-wrap: break-word' width='250' " & strToolTip & " rowspan='" & intitemrowspan & "' align='center' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dtHdr.Rows(j).Item("DPlace")) & "</a>")
                    Response.Write("&nbsp;</td>")


                    'Checkbox
                    Response.Write("<td align='center' valign='top' rowspan='" & intitemrowspan & "' class='BorderTopSilver BorderLeft XXSmall BorderRightSilver'>")
                    strValue = Trim(dtHdr.Rows(j).Item("pRowID")) & "|" & Trim(dtHdr.Rows(j).Item("Status")) & ""
                    Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                    Response.Write("&nbsp;</td>")
                Else
                    Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & "  class='BorderLeft' rowspan='" & intitemrowspan & "' align='center' valign='top'   ></td>")
                    Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & "  class='BorderLeft' rowspan='" & intitemrowspan & "' align='center' valign='top'   ></td>")
                    Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & "  class='BorderLeft BorderRightSilver' rowspan='" & intitemrowspan & "' align='center' valign='top'   ></td>")
                End If
                iCheckbox += 1

                Response.Write("</tr>")
            Next
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            'Data Entry Part End

            Response.Write("<tr><td align='center' colspan='" & IIf(strVPOID = "11", "18", IIf(strVPOID = "01", "14", "21")) & "' valign='top' class='BorderBottomSilver'></td></tr>")
            Response.Write("</table>")

            Dim sbScript As New System.Text.StringBuilder
            sbScript.Append("<script type='text/javascript' language='javascript'>" & vbNewLine)
            'sbScript.Append("   SetAttributeByID('chkGenerateTnASelectAll', 'chk', 'visibility', 'hidden');" & vbNewLine)
            sbScript.Append("</script>" & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@FillGrid_JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

        


        Private Sub Fill_Material(ByVal strHdrPRowID As String, ByVal strAnchorVPOEntry As String, ByVal iHdr As Integer, ByVal chckbox As Integer, ByRef iDelvPart As Integer)
            Dim strMaterialBody, strToolTip, strMaterialBody_M, strToolTip_M, strValue_Hdr, iDelvPartProcess As String
            strToolTip = "" : iDelvPartProcess = 0
            If IsNothing(dtDtlHdr) Then
                For i = 0 To IIf(strVPOID = "11", 7, 3)
                    Response.Write("<td align='center' colspan='1' valign='top' class='BorderLeft BorderTopSilver'></td>")
                Next

                Exit Sub
            End If
            Dim dRow_Output, dRow_Material, dRow_Process As DataRow()
            dRow_Output = dtDtlHdr.Select(" VPOHdrID='" & strHdrPRowID & "' And Isnull(VPOItemDtlID,'')=''  ")

            If dRow_Output.Length < 1 Then
                For i = 0 To IIf(strVPOID = "11", 7, 3)
                    Response.Write("<td align='center' colspan='1' valign='top' class='BorderLeft BorderTopSilver'></td>")
                Next

                Exit Sub
            End If




            Dim SeqNo As Integer

            'dRow_Output For Issue Material By Deepak 22Oct 2014


          

            For intBm = 0 To dRow_Output.Length - 1
                SeqNo = intBm + 1


                'ToolTip Text For Material By Deepak 22Oct,2014
                strMaterialBody = "Material Code - " & Trim(dRow_Output(intBm)("ItemNo")) & "<br />"
                If Val(dRow_Output(intBm)("NumVal1")) = 1 Then strMaterialBody &= "Color- " & Trim(dRow_Output(intBm)("ColorName")) & "<br />"
                If Val(dRow_Output(intBm)("NumVal2")) = 1 Then strMaterialBody &= "Size- " & Trim(dRow_Output(intBm)("SizeName")) & "<br />"
                strMaterialBody &= "Delivery Date- " & CommonFxn.DateCheck.DateToString(dRow_Output(intBm)("DelvDate")) & "<br />"
                strMaterialBody &= "Delivery Place- " & Trim(dRow_Output(intBm)("DPlace")) & "<br />"

                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strToolTip = " title='header=[" & Replace(Trim("Material Detail"), "'", "&#039;") & "&nbsp;" _
              & "<sup class=ErrorMessage></sup>" _
              & "] " _
              & "body=[<span>" & strMaterialBody & "</span>]'"
                End If
                'ToolTip Text For Material By Deepak 22Oct,2014

                If (intBm > 0) Then


                    If dRow_Output.Length > 1 And intBm = 1 And iDelvPart = 0 Then
                        iDelvPart = 1
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderLeft BorderTopSilver'>")
                        Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(iHdr).Item("DelvDate")) & "</a></td>")
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderLeft BorderTopSilver'>")
                        Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dtHdr.Rows(iHdr).Item("DPlace")) & "</a></td>")
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderRightSilver BorderLeft BorderTopSilver'>")
                        strValue_Hdr = Trim(dtHdr.Rows(iHdr).Item("pRowID")) & "|" & Trim(dtHdr.Rows(iHdr).Item("Status")) & ""
                        Response.Write("<input type='checkbox' id='chkSelect_" & chckbox & "' name='chkSelect_" & chckbox & "' value='" & Replace(Replace(strValue_Hdr, ",", "~"), "'", "&#039;") & "' /></td>")
                    Else
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderLeft'></td>")
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderLeft'></td>")
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderRightSilver BorderLeft'></td>")
                    End If


                    Response.Write("</tr>")
                    Response.Write("<tr>")

                    For I = 0 To 6
                        Response.Write("<td align='center' colspan='1' valign='top' " & IIf(I > 2, "class='BorderLeft'", "") & "></td>")
                    Next

                End If

                Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " align='center'  valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(SeqNo) & ".</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " align='left' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dRow_Output(intBm)("ItemDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' width='250' align='right' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Format(dRow_Output(intBm)("OrderQty"), "#,##0.##") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' width='250' align='left' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dRow_Output(intBm)("PUnit")) & "</a>")
                Response.Write("&nbsp;</td>")

                'In Case Of Input Material Then True OtherWise False By Deepak 22Oct,2014
                If strVPOID = "11" Then
                    dRow_Material = dtRMaterial.Select("Isnull(VPOItemDtlID,'')='" & Trim(dRow_Output(intBm)("pRowID")) & "'  ")
                    If dRow_Material.Length > 0 Then

                        For U = 0 To dRow_Material.Length - 1

                            If U > 0 Then
                                If iDelvPart = 0 And U = 1 Then
                                    iDelvPart = 1
                                    Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderLeft BorderTopSilver'>")
                                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(iHdr).Item("DelvDate")) & "</a></td>")
                                    Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderLeft BorderTopSilver'>")
                                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dtHdr.Rows(iHdr).Item("DPlace")) & "</a></td>")
                                    Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderRightSilver BorderLeft BorderTopSilver'>")
                                    strValue_Hdr = Trim(dtHdr.Rows(iHdr).Item("pRowID")) & "|" & Trim(dtHdr.Rows(iHdr).Item("Status")) & ""
                                    Response.Write("<input type='checkbox' id='chkSelect_" & chckbox & "' name='chkSelect_" & chckbox & "' value='" & Replace(Replace(strValue_Hdr, ",", "~"), "'", "&#039;") & "' /></td>")
                                End If

                                Response.Write("</tr>")
                                Response.Write("<tr>")
                                For I = 0 To 10
                                    Response.Write("<td align='center' colspan='1' valign='top' " & IIf(I > 2, "class='BorderLeft'", "") & "></td>")
                                Next
                            End If

                            strToolTip_M = ""
                            'ToolTip Text For Input Material By Deepak 22Oct,2014
                            '  strMaterialBody_M = "Material Code - " & Trim(dRow_Material(0)("RMat_Name")) & "<br />"
                            '  If Val(dRow_Material(0)("NumVal1")) = 1 Then strMaterialBody &= "Color- " & Trim(dRow_Material(0)("RMat_ColorDs")) & "<br />"
                            '  If Val(dRow_Material(0)("NumVal2")) = 1 Then strMaterialBody &= "Size- " & Trim(dRow_Material(0)("RMat_ColorDs")) & "<br />"
                            '  strMaterialBody_M &= "Issue Date- " & CommonFxn.DateCheck.DateToString(dRow_Material(0)("IssueDate")) & "<br />"
                            '  strMaterialBody_M &= "Issue Place- " & Trim(dRow_Material(0)("IssuePlace")) & "<br />"
                            '  If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            '      strToolTip_M = " title='header=[" & Replace(Trim("Issue Material"), "'", "&#039;") & "&nbsp;" _
                            '& "<sup class=ErrorMessage></sup>" _
                            '& "] " _
                            '& "body=[<span>" & strMaterialBody_M & "</span>]'"
                            '  End If
                            'ToolTip Text For Input Material By Deepak 22Oct,2014

                            Response.Write("<td align='center' colspan='1' valign='top' " & strToolTip_M & " class='BorderLeft BorderTopSilver'>" & Trim(dRow_Material(U)("RMat_Name")) & "</td>")
                            Response.Write("<td align='center' colspan='1' valign='top' " & strToolTip_M & " class='BorderLeft BorderTopSilver'>" & Format(dRow_Material(U)("IssueQty"), "#,##0.##") & "</td>")

                            dRow_Process = dtMaterialProcess.Select("VPORawMatID='" & Trim(dRow_Material(U)("pRowID")) & "'")
                            Response.Write("<td align='center' colspan='2' valign='top' class='BorderLeft BorderTopSilver'>")
                            If dRow_Process.Length > 0 Then
                                Response.Write("<table>")
                                For P = 0 To dRow_Process.Length - 1
                                    Response.Write("<tr>")
                                    Response.Write("<td>" & P + 1 & ".</td>")
                                    Response.Write("<td>" & Trim(dRow_Process(P).Item("ProcessDescr")) & "</td>")
                                    Response.Write("</tr>")

                                Next
                                Response.Write("</table>")
                            End If
                            Response.Write("</td>")

                        Next

                    Else
                        Response.Write("<td align='center' colspan='1' valign='top' class='BorderLeft BorderTopSilver'></td>")
                        Response.Write("<td align='center' colspan='1' valign='top' class='BorderLeft BorderTopSilver'></td>")
                        Response.Write("<td align='center' colspan='2' valign='top' class='BorderLeft BorderTopSilver'>")
                    End If




                    'In Case Of Input Material Then True OtherWise False By Deepak 22Oct,2014


                    'In Case Of Material Process Then True OtherWise False By Deepak 22Oct,2014

                    'intRowSpan = intRowSpan + intProcessRow

                    'In Case Of Material Process Then True OtherWise False By Deepak 22Oct,2014


                End If

            Next



        End Sub

        Private Sub Fill_InputOutputMaterial(ByVal strHdrPRowID As String, ByVal strAnchorVPOEntry As String, ByVal iHdr As Integer, ByVal chckbox As Integer, ByRef iDelvPart As Integer)
            Dim strMaterialBody_Inp, strToolTip_Inp, strMaterialBody_Out, strToolTip_Out, strValue_Hdr As String
            strToolTip_Inp = "" : strMaterialBody_Inp = "" : strMaterialBody_Out = "" : strToolTip_Out = "" : strValue_Hdr = ""

            Dim dRow_Inp, dRow_Out As DataRow()
            dRow_Inp = Nothing : dRow_Out = Nothing
            Dim i_Max, i_Inp, i_Out, i_Seq As Integer
            i_Inp = 0 : i_Out = 0 : i_Max = 0 : i_Seq = 0
            If Not dtMaterial_Inp Is Nothing Then
                dRow_Inp = dtMaterial_Inp.Select("VPOHdrID='" & strHdrPRowID & "'")
                i_Inp = dRow_Inp.Length
            End If
            If Not dtMaterial_Out Is Nothing Then
                dRow_Out = dtMaterial_Out.Select("VPOHdrID='" & strHdrPRowID & "'")
                i_Out = dRow_Out.Length
            End If
            i_Max = IIf(i_Inp > i_Out, i_Inp, i_Out)

            If i_Max <= 0 Then
                For i = 0 To 7
                    Response.Write("<td align='center' colspan='1' valign='top' class='BorderLeft BorderTopSilver'></td>")
                Next

                Exit Sub
            End If

          
            For I = 0 To i_Max - 1
                i_Seq = I + 1


                If (I > 0) Then

                    If I = 1 And i_Max > 0 Then
                        iDelvPart = 1
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderLeft BorderTopSilver'>")
                        Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(iHdr).Item("DelvDate")) & "</a></td>")
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderLeft BorderTopSilver'>")
                        Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dtHdr.Rows(iHdr).Item("DPlace")) & "</a></td>")
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderRightSilver BorderLeft BorderTopSilver'>")
                        strValue_Hdr = ""
                        strValue_Hdr = Trim(dtHdr.Rows(iHdr).Item("pRowID")) & "|" & Trim(dtHdr.Rows(iHdr).Item("Status")) & ""
                        Response.Write("<input type='checkbox' id='chkSelect_" & chckbox & "' name='chkSelect_" & chckbox & "' value='" & Replace(Replace(strValue_Hdr, ",", "~"), "'", "&#039;") & "' /></td>")
                    Else
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderLeft " & IIf(I > 0, "BorderTopSilver", "") & "'></td>")
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderLeft " & IIf(I > 0, "BorderTopSilver", "") & "'></td>")
                        Response.Write("<td align='center' colspan='1' valign='top' class='BordeRight BorderRightSilver BorderLeft " & IIf(I > 0, "BorderTopSilver", "") & "'></td>")
                    End If

                   
                    Response.Write("</tr>")
                    Response.Write("<tr>")

                    For K = 0 To 8
                        Response.Write("<td align='center' colspan='1' valign='top' " & IIf(K > 2, "class='BorderLeft'", "") & "></td>")
                    Next

                End If


                If I < i_Out And (Not dRow_Out Is Nothing) And i_Out > 0 Then
                    Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip_Out & " align='center'  valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(i_Seq) & ".</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip_Out & " align='left' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dRow_Out(I)("IntroCode")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td style='word-wrap: break-word' width='250' align='right' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Format(dRow_Out(I)("QTY"), "#,##0.##") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td style='word-wrap: break-word' width='250' align='left' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dRow_Out(I)("CUnit")) & "</a>")
                    Response.Write("&nbsp;</td>")
                Else
                    For J = 0 To 3
                        Response.Write("<td style='word-wrap: break-word' width='250' align='right' valign='top' class='BorderLeft XXSmall " & IIf(I = 0, "BorderTopSilver", "") & "'>")
                    Next
                End If

                If I < i_Inp And (Not dRow_Inp Is Nothing) And i_Inp > 0 Then
                    Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip_Out & " align='center'  valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(i_Seq) & ".</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip_Out & " align='left' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dRow_Inp(I)("IntroCode")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td style='word-wrap: break-word' width='250' align='right' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Format(dRow_Inp(I)("QTY"), "#,##0.##") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td style='word-wrap: break-word' width='250' align='left' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorVPOEntry & "'>" & Trim(dRow_Inp(I)("CUnit")) & "</a>")
                    Response.Write("&nbsp;</td>")
                Else
                    For J = 0 To 3
                        Response.Write("<td style='word-wrap: break-word' width='250' align='right' valign='top' class='BorderLeft XXSmall " & IIf(I = 0, "BorderTopSilver", "") & "'>")
                    Next
                End If



            Next


        End Sub

        
#End Region

#Region "Bulk Update Work"
        Protected Sub btnBulkUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim arrCheck(), arrChk(), iAction As String
            Dim i As Int16
            Dim blnSuccess As Boolean
            iAction = (Request("hdBulkActionType"))
            If Val(iAction) < 1 Then Exit Sub
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")


            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For
                blnSuccess = CommonFxn.ExecuteQuery("Begin Tran") >= 0

                If iAction = 7 Then
                    'If blnSuccess Then blnSuccess = POFxn.RemoveVPO(arrChk(0), arrChk(1))
                Else
                    If blnSuccess Then blnSuccess = BulkUpdate(iAction, arrChk(0), arrChk(1))
                End If

                If blnSuccess Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            Next

            If Not FillData() Then Exit Sub
        End Sub

        Public Function BulkUpdate(ByVal sNewtatus As String, ByVal sVPO_HdrID As String, ByVal sOldStatus As String) As Boolean
            'Validation
            If Val(sOldStatus) = Val(sNewtatus) Then Return False

            ' Do not allow any status after [Close] or [Cancel]
            If Val(sOldStatus) = 65 OrElse Val(sOldStatus) = 50 Then Return False

            ' Do not allow [Ready] after [Approve]
            If Val(sOldStatus) = 70 AndAlso Val(sNewtatus) = 20 Then Return False

            ' Do not allow Close or approve directly after In-Progress
            If Val(sOldStatus) = 0 AndAlso (Val(sNewtatus) = 65 OrElse Val(sNewtatus) = 70) Then Return False

            'If (Val(sOldStatus) = 20 And IsPOApprovalEnabled = False) Or (Val(sOldStatus) And IsPOApprovalEnabled) = 70 Then Return False

            'If Val(sOldStatus) = 70 And Val(sNewtatus) = 65 Then Return False
            'If Val(sOldStatus) = 65 And (Val(sNewtatus) = 70 Or Val(sNewtatus) = 50 Or Val(sNewtatus) = 20) Then Return False
            'If Val(sOldStatus) = 50 And (Val(sNewtatus) = 70 Or Val(sNewtatus) = 65 Or Val(sNewtatus) = 20) Then Return False

            'Close only after approval
            If Val(sOldStatus) = 70 And Val(sNewtatus) <> 65 Then Return False

            If (Val(sNewtatus) = 65 And (Val(sOldStatus) <> 70 And IsPOApprovalEnabled)) Or (Val(sNewtatus) = 65 And (Val(sOldStatus) <> 20 And IsPOApprovalEnabled = False)) Then Return False


            Dim IsVPOApprovalBasedOrNot As Integer = 0
            '1-Means PO Not Approval,2-Means PO Approval Based

            If (Val(sNewtatus) = 70 And IsPOApprovalEnabled) Or (Val(sNewtatus) = 20 And IsPOApprovalEnabled = False) Then
                IsVPOApprovalBasedOrNot = IIf(IsPOApprovalEnabled, 2, 1)
            End If

            'Validation
            strSql = " Update VPOHdr Set Status = '" & sNewtatus & "', ApprovalStatus=" & IsVPOApprovalBasedOrNot & ", "
            strSql &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
               " Where pRowID = '" & sVPO_HdrID & "' "

            If CommonFxn.ExecuteQuery(strSql) < 0 Then
                ErrorCode2Msg("Can not Set Status!")
                Return False
            End If


            Return True
        End Function

#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../../ajax/BuyerEaseBH.VendorPONAV,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VendorPONAV', VendorPONAV, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' -------------------- Page Load ----------------------------------------------

            sbScript.Append("function pload() { " & vbNewLine)

            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If

            sbScript.Append("   var objFrame =  GetObjectByID('ifrBody');" & vbNewLine)

            sbScript.Append("   if(objFrame != null) { " & vbNewLine)
            sbScript.Append("       objFrame.height = screen.availHeight - 330; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------------------

            '---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("       iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if (iAction == 101) " & vbNewLine)
            sbScript.Append("           oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       else " & vbNewLine)
            sbScript.Append("           oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE PO.'); return; }" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)

            sbScript.Append("   if(iAction == 101) {    // Generate TnA Bulk" & vbNewLine)
            sbScript.Append("       jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=" & strOptionID & "&EntryMode=55&StatusID='+iAction+'" & _
                                    "&ReturnField=hdBulkUpdateAddParam&PostActionButton=" & btnBulkUpdate.ClientID & "', 'Genarate T n A...', 1, false, false, 360, 300);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else if(iAction == 50) {   // Get Cancellation Reason" & vbNewLine)
            sbScript.Append("       jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=345&OptionID=" & strOptionID & "&CancelID=&CancelDs=" & _
                                    "&ReturnField=hdBulkUpdateAddParam&PostActionButton=" & btnBulkUpdate.ClientID & "', 'Specify Cancellation Reason...', 1, false, false, 360, 250);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {                      // - Hold; Close; Approve; Rework; Update CBM..." & vbNewLine)
            sbScript.Append("       if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)
            sbScript.Append("       SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------



            ' ----------------------------------------------------------------------
            sbScript.Append("function UploadAFileToSelectedPOs() {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '|') + GetValue('hdPORowID', i + 1);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   if(IsBlank(str)) {" & vbNewLine)
            sbScript.Append("       alert('Select POs first for which the File is to be Uploaded.');" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   jsCallMasterForm( 'UPLOADFILE', str, '51', '<%=Trim(strPOTypesDescr)%>', '1', '0', '<%=Trim(strOptionID)%>');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------  



            ' ----------------------------------------------------------------------
            sbScript.Append("function ChangePOView() { " & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnView.ClientID & "', '', 'click',''); " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

            If Not String.IsNullOrEmpty(sbPageScript) Then
                sbPageScript = "<script type='text/javascript' language='javascript'>" & vbNewLine & sbPageScript & vbNewLine & "</script>"
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@PAGEJSScript" & Convert.ToString(Me.ClientID), sbPageScript.ToString(), False)
            End If
        End Sub
#End Region

#Region "Common Function"
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region
    End Class

End Namespace
