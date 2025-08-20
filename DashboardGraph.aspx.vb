Imports System.Web.UI.DataVisualization.Charting

Namespace BuyerEaseBH

    Partial Class DashboardGraph
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet

        Dim intPOStatRow, intPOStatValue As Integer
        Public strUserParam, strSelectionString As String
        Public sContentID As String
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
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strUserParam = Trim(Request("param"))
            sContentID = Trim(Request("ContentID"))
            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
                Exit Sub
            End If
            Me.Title = "Welcome to " & Trim(CommonFxn.SystemValues.Item("ProductName")) & " - a Tool to simplify buying process"
        End Sub

        Private Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.PreRender
            BuildClientSideScript()
         
            Select Case sContentID
                Case "91"   'Commission Statistics
                    ShowCommissionStaistics()
                Case "92"   'Commercial Invoice Statistics
                    ShowInvoiceStaistics()
                Case "81"   ' PO Periodic Comparison
                    ShowPOPeriodicComparison()
                Case "93"   ' Commission Periodic Comparison
                    ShowCommissionPeriodicComparison()
                Case "94"   ' Commission Periodic Projection
                    ShowCommissionPeriodicProjection()
                Case "95"   ' Commission Receipt Periodic Comparison
                    ShowCommissionReceiptPeriodicComparison()
                Case "96"   ' Customer PO Growth Comparison
                    ShowPOGrowthComparison()
                Case Else   ' Customer PO Statistics
                    ShowPOStaistics()
            End Select

        End Sub
#End Region

#Region " Staistics "
        Private Sub ShowPOStaistics()
            Dim strQry, strXValue, strYValue, strJoinON, strValue, strValue1, strDtValue1, strDtValue2, strFilterCondition As String
            Dim dtSelCri As DataTable

            strSelectionString = "" : strValue = "" : strValue1 = ""
            ' -- Initialize Variables --------------------------------
            dtSelCri = FrontObject.GetFormConfigObjectDetail("BUYEREASEDASHBOARD", "CS51")
            intPOStatRow = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 1, strValue1))
            intPOStatValue = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 2))
            strSelectionString = "Displaying PO " & IIf(intPOStatValue = 2, "Quantity", IIf(intPOStatValue = 1, "Value", "Count")) _
                & " for " & strValue1
            ' --------------------------------------------------------

            ' -- Load PO Statistics Type -----------------------------
            strXValue = "" : strYValue = "" : strJoinON = ""
            GetXValue_PO(intPOStatRow, strXValue, strJoinON)

            Select Case intPOStatValue
                Case 1               ' PO Value
                    strValue = "dbo.GetCurrConvRate( POHdr.CurrencyID, 1, " & _
                        " '" & CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.ID) & "', " & _
                        " '" & CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.ID) & "', " & _
                        " ISNULL(POItemHdr.ExtendedDt, ISNULL(POItemHdr.ConfirmDelDt, POHdr.ReciptDate)) )"
                    strYValue = "SUM( (POItemHdr.Qty*POItemHdr.Price) * " & strValue & ")"
                Case 2                  ' PO Quantity
                    strYValue = "SUM(POItemHdr.Qty)"
                Case Else                  ' PO Count
                    strYValue = "Count(DISTINCT POHdr.pRowID)"
            End Select
            ' -----------------------------------------------------------

            ' == Build Query ============================================================================================
            ' -- Select Clause ------------------------------------------
            strQry = " Select " & strXValue & " As GroupName1, " & strYValue & " As YValue1 " & _
                " From POItemHdr " & _
                " Inner Join POHdr /*WItem As POItemHdr*/ on POHdr.pRowID = POItemHdr.POID " & _
                " " & strJoinON & " " & _
                " Where Convert(int, POHdr.POType) < 50 "
            ' -----------------------------------------------------------

            ' -- Build Where Condition ----------------------------------
            BuildWhere_PO(strQry, dtSelCri)
            ' -----------------------------------------------------------

            ' -- Period ----------------------------------------------
            strValue1 = "" : strDtValue1 = "" : strDtValue2 = ""
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 51, strValue1, strDtValue1, strDtValue2, strValue)
            If Val(strFilterCondition) > 0 And Trim(strDtValue1) <> "" And Trim(strDtValue2) <> "" Then
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue1) & ": " _
                    & Replace(Replace(CommonFxn.DateCheck.GetDateRange(strDtValue1, strDtValue2, 1), "period ", ""), "date ", "")
                strValue = ""
                Select Case Val(strFilterCondition)
                    Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(strFilterCondition = 99, "recAddDt", IIf(strFilterCondition = 98, "recDt", IIf(strFilterCondition = 2, "BuyerPODt", "ReciptDate")))
                        strQry &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "

                    Case 11, 12, 13, 14, 15, 17, 18, 19
                        If strFilterCondition = 19 Then        ' 19 - Ship Date
                            strValue = "POItemHdr.ShipDt"
                        ElseIf strFilterCondition = 18 Then    ' 18 - Shipment Target Date
                            strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                        ElseIf strFilterCondition = 17 Then    ' 17 - ETD
                            strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                        ElseIf strFilterCondition = 15 Then    ' 15 - Latest Delivery Date
                            strValue = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                        ElseIf strFilterCondition = 14 Then    ' 14 - Ext. Delivery Date
                            strValue = "POItemHdr.ExtendedDt"
                        ElseIf strFilterCondition = 13 Then    ' 13 - Ex-Factory
                            strValue = "POItemHdr.ExFactory"
                        ElseIf strFilterCondition = 12 Then    ' 12 - Confirmed for
                            strValue = "POItemHdr.ConfirmDelDt"
                        Else                                        ' 11 - Delivery Date
                            strValue = "POItemHdr.DeliveryDt"
                        End If
                        strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "

                    Case 16                     ' 16 - Shipment Planned for
                        strQry &= " And POItemHdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                            "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                            "   Where vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                            "       And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            "       And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " " & _
                            "   ) "

                    Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                        strValue = IIf(strFilterCondition = 26, "StartDt", IIf(strFilterCondition = 27, "EndDt", "TnAAddDt"))
                        strQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                            "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "       And POItemDtl." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " " & _
                            "   ) "

                    Case 30, 31, 32, 33, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                        strValue = "" : strValue1 = ""
                        If strFilterCondition < 50 Then
                            strValue = "EstimatedDt"
                            strValue1 &= " And POTnA.ActualDt is null "
                        Else
                            strValue = "ActualDt"
                        End If

                        If InStr("--31--51--", strFilterCondition) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000001' "
                        ElseIf InStr("--32--52--", strFilterCondition) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000002' "
                        ElseIf InStr("--33--53--", strFilterCondition) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000003' "
                        End If

                        strQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                            "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                            "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "       And POTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            "       And DateAdd(d, -1, POTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " " & _
                            "       " & strValue1 & " " & _
                            "   ) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Period ----------------------------------------
            strQry &= " Group By " & strXValue & " Order By YValue1 Desc "

            ds = CommonFxn.GetData(strQry)
            ' ===========================================================================================================

            ' -- Display Chart ------------------------------------------
            DisplayMSChart(ds.Tables(0))
            ' -----------------------------------------------------------
        End Sub

        Private Sub DisplayMSChart(ByVal dt As DataTable, Optional ByVal DefineThreshold As Boolean = True, Optional ByVal TopN As Integer = 5, Optional ByVal Width As Integer = 700, Optional ByVal Height As Integer = 400)
            Dim MSChart As New Chart()
            Dim s As New Series()
            Dim area As New ChartArea()
            Dim lCol As New Legend()
            Dim strValue As String

            ' ----------------- Set Chart Properties ------------------
            MSChart.Width = Width
            MSChart.Height = Height
            MSChart.BorderSkin.SkinStyle = BorderSkinStyle.Emboss
            MSChart.Palette = ChartColorPalette.BrightPastel
            MSChart.BorderlineDashStyle = ChartDashStyle.Solid
            MSChart.BackGradientStyle = GradientStyle.TopBottom
            MSChart.BackColor = System.Drawing.Color.FromArgb(211, 223, 240)
            MSChart.IsSoftShadows = False
            MSChart.Titles.Add(strSelectionString)
            MSChart.Titles(0).Font = New Drawing.Font(MSChart.Titles(0).Font, Drawing.FontStyle.Bold)
            ' ---------------------------------------------------------

            ' ----------------- Add Legend ----------------------------
            lCol.BackColor = System.Drawing.Color.Transparent
            lCol.IsTextAutoFit = True
            lCol.IsEquallySpacedItems = True
            MSChart.Legends.Add(lCol)
            ' ---------------------------------------------------------

            ' ------------------ Add Series ---------------------------
            MSChart.Series.Add(s)
            MSChart.Series(0).ChartType = SeriesChartType.Pie
            MSChart.Series(0).Label = "#PERCENT{P1}"
            MSChart.Series(0).LabelBorderColor = Drawing.Color.Silver
            MSChart.Series(0).LabelBackColor = Drawing.Color.LightYellow
            MSChart.Series(0).BorderColor = Drawing.Color.Gray

            MSChart.Series(0)("PieLabelStyle") = "Outside"
            MSChart.Series(0)("PieDrawingStyle") = "Concave"
            If DefineThreshold Then
                MSChart.Series(0)("CollectedThreshold") = TopN
                MSChart.Series(0)("CollectedLegendText") = "Others"
                MSChart.Series(0)("CollectedSliceExploded") = True
                MSChart.Series(0)("CollectedColor") = "Green"
            End If
            ' ---------------------------------------------------------

            ' ------------------- Add Chart Area ----------------------
            MSChart.ChartAreas.Add(area)
            MSChart.ChartAreas(0).BackSecondaryColor = System.Drawing.Color.Transparent
            MSChart.ChartAreas(0).ShadowColor = System.Drawing.Color.Transparent
            MSChart.ChartAreas(0).BackColor = System.Drawing.Color.Transparent
            MSChart.ChartAreas(0).BackGradientStyle = GradientStyle.TopBottom
            ' ---------------------------------------------------------  

            ' ------------------- Add Data to Chart -------------------
            For i As Integer = 0 To dt.Rows.Count - 1
                MSChart.Series(0).Points.AddY(dt.Rows(i)("YValue1"))
                strValue = dt.Rows(i)("GroupName1").ToString()
                strValue &= vbNewLine & "(" & Format(Val(dt.Rows(i).Item("YValue1")), IIf(intPOStatValue = 1, Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & " #,##,##,##0", Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & " ")) & ") " & vbNewLine
                MSChart.Series(0).Points(i).LegendText = strValue
            Next
            ' ---------------------------------------------------------  

            MSChartPlaceholder.Controls.Add(MSChart)
        End Sub
#End Region

#Region " Statistics Data Load "
        Private Sub ShowCommissionStaistics()
            Dim strQry, strXValue, strYValue, strJoinON, strValue1, strValue, sWhere, sView, strFilterCondition, strDtValue1, strDtValue2 As String
            Dim dtSelCri As DataTable
            strSelectionString = "" : strValue = "" : strValue1 = "" : strJoinON = "" : sWhere = "" : sView = "" : strFilterCondition = ""


            dtSelCri = FrontObject.GetFormConfigObjectDetail("BUYEREASEDASHBOARD", "CS91")

            'GroupBy Case
            intPOStatRow = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 1, strValue1))

            'Count Type(Value,Count)
            intPOStatValue = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 2))


            'Customer~11|Customer Department~12|Customer Country~13|Buyer~14|Vendor~15|Vendor Contact~16|Vendor Zone~17|Division~18|M R~22|L R~24|Season~26|Price Term~28|Payment Term~30|Product~32|Product Category~34|Product Sub Category~36|PO Level~38
            Select Case intPOStatRow
                Case 0           ' Customer and Vendor
                    strValue1 = "Associate Wise"
                    strXValue = " (Case When CS.AssociateTypeID='01' Then 'Customer' Else 'Vendor' End) "
                Case 12           ' Customer Department
                    strValue1 = "Customer Department"
                    strXValue = " ISNULL(fk2.MainDescr,'[Department not Specified]') "
                    strJoinON &= "Left Join AssoDepartment fk1 on fk1.AssoID=CS.AssoID And fk1.pRowID=CS.DepartmentID "
                    strJoinON &= "Left Join GenMst fk2 on fk2.pGenRowID = fk1.DeptID  "
                    sWhere = " And DNHdr.AssociateTypeID='01' "
                Case 13           ' Customer Country
                    strValue1 = "Customer Country"
                    strXValue = " ISNULL(fk2.MainDescr,'[Country not Specified]') "
                    strJoinON &= "Left Join AssoHeader fk0 on fk0.pRowID = CS.AssoID "
                    strJoinON &= "Left Join AssoAddress fk1 on fk1.AddrType = '01' And fk1.AssoID = fk0.pRowID And fk1.AssoMainID = '01'  "
                    strJoinON &= "Left Join GenMst fk2 on fk2.pGenRowID = fk1.CountryID "
                    sWhere = " And DNHdr.AssociateTypeID='01' "
                Case 14           ' Buyer
                    strValue1 = "Buyer"
                    strXValue = "ISNULL(fk1.DisplayName,'[Buyer not Specified]') "
                    strJoinON &= "Left Join AssoContact fk1 on fk1.AssoID = CS.AssoID And fk1.pRowID =CS.AssoContactID "
                    sWhere = " And DNHdr.AssociateTypeID='01' "
                Case 15           ' Vendor
                    strValue1 = "Vendor"
                    strXValue = "ISNULL(fk0.DisplayName,'[Vendor not Specified]')"
                    strJoinON &= " Left Join AssoHeader fk0 on fk0.pRowID = CS.AssoID   "
                    sWhere = " And DNHdr.AssociateTypeID='02' "
                Case 16           ' Vendor Contact
                    strValue1 = "Vendor Contact"
                    strXValue = "ISNULL(fk1.DisplayName,'[Vendor Contact not Specified]')"
                    strJoinON &= "Left Join AssoContact fk1 on fk1.AssoID = CS.AssoID And fk1.pRowID=CS.AssoContactID"
                    sWhere = " And DNHdr.AssociateTypeID='02' "
                Case 17           ' Vendor Zone
                    strValue1 = "Vendor Zone"
                    strXValue = "ISNULL(fk2.MainDescr,'[Vendor Zone not Specified]')"
                    strJoinON &= "Left Join AssoAddress fk1 on fk1.AddrType = '01' And fk1.AssoID = CS.AssoID And fk1.AssoMainID = '02' "
                    strJoinON &= "Left Join GenMst fk2 on fk2.pGenRowID = fk1.ZoneID "
                    sWhere = " And DNHdr.AssociateTypeID='02' "
                Case 18           ' Team
                    strValue1 = "Team"
                    strXValue = "ISNULL(fk0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                    strJoinON &= " Left Join TeamHdr fk0 on fk0.pRowID = ISNULL(dbo.getPOIdsFromInvoice(CS.InvHdrID,'Team'),'') "
                Case 22           ' M R
                    strValue1 = "M R"
                    strXValue = "ISNULL(fk0.UserName,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")), "'", "''") & " not Specified]')"
                    strJoinON &= " Left Join SubTeamHeader fk0 on fk0.pRowID = ISNULL(dbo.getPOIdsFromInvoice(CS.InvHdrID,'MR'),'')"
                Case 24           ' L R
                    strValue1 = "L R"
                    strXValue = "ISNULL(fk0.UserName,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")), "'", "''") & " not Specified]')"
                    strJoinON &= " Left Join SubTeamHeader fk0 on fk0.pRowID = CS.LRID "
                Case 26           ' Season
                    strValue1 = "Season"
                    strXValue = "ISNULL(fk0.MainDescr,'[Season not Specified]') "
                    strJoinON &= "Left Join GenMst fk0 on fk0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(CS.InvHdrID,'Season'),'') "
                Case 28           ' Price Term
                    strValue1 = "Price Term"
                    strXValue = "ISNULL(fk0.MainDescr,'[Price Term not Specified]')"
                    strJoinON &= "Left Join GenMst fk0 on fk0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(CS.InvHdrID,'PriceTerms'),'') "
                Case 30           ' Payment Term
                    strValue1 = "Payment Term"
                    strXValue = "ISNULL(fk0.MainDescr,'[Price Term not Specified]') "
                    strJoinON &= "Left Join GenMst fk0 on fk0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(CS.InvHdrID,'PaymentTerms'),'') "
                Case 32           ' Product
                    strValue1 = "Product"
                    strXValue = "ISNULL(fk1.MainDescr,'[Product not Specified]') "
                    strJoinON &= "Left Join GenMst fk1 on fk1.pGenRowID =ISNULL(dbo.getPOIdsFromInvoice(CS.InvHdrID,'Product'),'')"

                Case 34           ' Product Cat
                    strValue1 = "Product Cat"
                    strXValue = "ISNULL(fk3.MainDescr,'[Product Category not Specified]') "
                    strJoinON &= "Left Join GenMst fk1 on fk1.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(CS.InvHdrID,'Product'),'') "
                    strJoinON &= "Left Join GenMst fk2 on fk2.pGenRowID = fk1.chrVal3 "
                    strJoinON &= "Left Join GenMst fk3 on fk3.pGenRowID = fk2.chrVal1 "

                Case 36           ' Product Sub Cat
                    strValue1 = "Product Sub Cat"
                    strXValue = "ISNULL(fk2.MainDescr,'[Product Sub-Category not Specified]') "
                    strJoinON &= "Left Join GenMst fk1 on fk1.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(CS.InvHdrID,'Product'),'') "
                    strJoinON &= "Left Join GenMst fk2 on fk2.pGenRowID = fk1.chrVal3"
                    strJoinON &= "Left Join GenMst fk3 on fk3.pGenRowID = fk2.chrVal1 "

                Case 38           ' PO Level
                    strValue1 = "PO Level"
                    strXValue = "ISNULL(fk0.MainDescr,'[PO Level not Specified]')"
                    strJoinON &= "Left Join GenMst fk0 on fk0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(CS.InvHdrID,'POLevel'),'')"

                Case Else         'Customer
                    strValue1 = "Customer"
                    strXValue = "ISNULL(fk0.DisplayName,'[Customer not Specified]')"
                    strJoinON &= " Left Join AssoHeader fk0 on fk0.pRowID = CS.AssoID  "
                    sWhere = " And DNHdr.AssociateTypeID='01' "
            End Select

            strSelectionString = "Displaying Commission " & IIf(intPOStatValue = 1, "Value", "Count") _
                & " for " & strValue1

            'Where Condition Start'Where Condition Start'Where Condition Start'Where Condition Start'Where Condition Start
            ' -- Customer -----------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 4, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                sWhere &= " And DNHdr.AssoID = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- Vendor -------------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 11, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                sWhere &= " And DNHdr.AssoID = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- Company ------------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 12, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                sWhere &= " And DNHdr.CompanyID = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- Order Status ----------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 31, , , , strValue)
            Select Case Val(strFilterCondition)
                Case 0                  ' 0 - Open
                    sWhere &= " And Convert(int,DNHdr.Status) in (0,20,70)  "
                    strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": Open"
                Case 20                 ' 20 - Hold
                    sWhere &= " And Convert(int,DNHdr.Status) = 20 "
                    strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": On Hold"
                Case 50                  ' 50 - Cancelled
                    sWhere &= " And Convert(int,DNHdr.Status) = 50  "
                    strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": Cancelled"
                Case 65                  ' 65 - Closed
                    sWhere &= " And  Convert(int,DNHdr.Status) = 65 "
                    strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": Closed"
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- Period ----------------------------------------------
            strValue1 = "" : strDtValue1 = "" : strDtValue2 = ""
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 51, strValue1, strDtValue1, strDtValue2, strValue)
            If Val(strFilterCondition) > 0 And Trim(strDtValue1) <> "" And Trim(strDtValue2) <> "" Then
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue1) & ": " _
                    & Replace(Replace(CommonFxn.DateCheck.GetDateRange(strDtValue1, strDtValue2, 1), "period ", ""), "date ", "")
                strValue = ""
                Select Case Val(strFilterCondition)
                    Case 19, 20, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(strFilterCondition = 99, "recAddDt", IIf(strFilterCondition = 98, "recDt", IIf(strFilterCondition = 20, "DNDueDt", "DNDt")))
                        sWhere &= " And DNHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            " And DateAdd(d, -1, DNHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "
                    Case 1
                        strValue = "InvDt"
                        sWhere &= " And InvoiceHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            " And DateAdd(d, -1, InvoiceHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Period ----------------------------------------

            'Where Condition End'Where Condition End'Where Condition End'Where Condition End'Where Condition End


            Select Case intPOStatValue
                Case 1               ' PO Value
                    strValue = "dbo.GetCurrConvRate(CS.CurrencyID, 1, " & _
                        " '" & CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.ID) & "', " & _
                        " '" & CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.ID) & "', " & _
                        " ISNULL(CS.DNDt, CS.DNDueDt )"
                    strYValue = "SUM( (CS.DNAmount) * " & strValue & ")"
                    strYValue = "SUM(CS.DNAmount) "

                    sView = CommissionView(intPOStatValue, sWhere, 0) 'View

                Case Else                  ' PO Count
                    strYValue = "Count(DISTINCT CS.DNHDRID)"
                    sView = CommissionView(intPOStatValue, sWhere, 0) 'View

            End Select
            ' -----------------------------------------------------------

            ''/ strSelectionString = ""

            ' -- Select Clause ------------------------------------------


            strQry = " Select " & strXValue & " As GroupName1, " & strYValue & " As YValue1 " & _
                " From (" & sView & ") As CS " & _
                " " & strJoinON & " " & _
                " "
            ' -----------------------------------------------------------

            strQry &= " Group By " & strXValue & " Order By " & strYValue & " Desc "

            ds = CommonFxn.GetData(strQry)

            ' -- Display Chart ------------------------------------------
            DisplayMSChart(ds.Tables(0))
            ' -----------------------------------------------------------
        End Sub
        Private Function CommissionView(ByVal iValueORCount As Integer, ByVal sWhere As String, Optional ByVal iPOJoin As Integer = 0) As String

            CommissionView = ""
            If iValueORCount = 1 Then
                CommissionView = "Select  DNHdr.DNDt,DNHdr.DNDueDt,Isnull(DNHdr.CurrencyID,'') AS CurrencyID,DNHdr.AssoID,DNHdr.AssociateTypeID,Isnull(DNHdr.AssoContactID,'') As AssoContactID,Isnull(DNHdr.AssoAddressID,'') As AssoAddressID, " & _
                     "Isnull(DNHdr.DepartmentID,'') AS DepartmentID,DNDtl.InvHdrID,InvoiceHdr.LRID,Sum(DNDtl.DNAmount ) As DNAmount " & _
                     "from DNHdr Inner Join DNDtl on DNDtl.DNHDRID=DNHdr.pRowID " & _
                     "Inner Join InvoiceHdr on DNDtl.InvHdrID=InvoiceHdr.pRowID "
                CommissionView &= " Where 1=1 " & sWhere
                CommissionView &= " Group By DNHdr.DNDt,DNHdr.DNDueDt,Isnull(DNHdr.CurrencyID,''),DNHdr.AssoID,DNHdr.AssociateTypeID,DNHdr.AssoContactID,DNHdr.AssoAddressID,DNHdr.DepartmentID,DNDtl.InvHdrID,InvoiceHdr.LRID "

            Else
                CommissionView = " " & _
                    "Select  DNHdr.pRowID As DNHDRID,DNHdr.DNDt,DNHdr.DNDueDt,Isnull(DNHdr.CurrencyID,'') As CurrencyID,DNHdr.AssoID,DNHdr.AssociateTypeID,Isnull(DNHdr.AssoContactID,'') As AssoContactID,Isnull(DNHdr.AssoAddressID,'') As AssoAddressID, " & _
                    "Isnull(DNHdr.DepartmentID,'') AS DepartmentID,DNDtl.InvHdrID,InvoiceHdr.LRID " & _
                    "from DNHdr Inner Join DNDtl on DNDtl.DNHDRID=DNHdr.pRowID " & _
                    "Inner Join InvoiceHdr on DNDtl.InvHdrID=InvoiceHdr.pRowID " & _
                    ""
                CommissionView &= " Where 1=1 " & sWhere
                CommissionView &= " Group By DNHdr.pRowID,DNHdr.DNDt,DNHdr.DNDueDt,Isnull(DNHdr.CurrencyID,''),DNHdr.AssoID,DNHdr.AssociateTypeID,DNHdr.AssoContactID,DNHdr.AssoAddressID,DNHdr.DepartmentID,DNDtl.InvHdrID,InvoiceHdr.LRID "
            End If

        End Function

#End Region

#Region " Customer PO Periodic Comparison "
        Private Sub ShowPOPeriodicComparison()
            Dim strQry, strXValue, strYValue, strJoinON, strValue, strValue1, strDtValue1, strDtValue2, strFilterCondition, sWhere As String
            Dim dtSelCri As DataTable
            Dim arrParamString() As String
            arrParamString = New String(120) {}

            strSelectionString = "" : strValue = "" : strValue1 = "" : sWhere = ""
            ' -- Initialize Variables --------------------------------
            dtSelCri = FrontObject.GetFormConfigObjectDetail("BUYEREASEDASHBOARD", "CS81")
            intPOStatRow = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 1, strValue1))
            intPOStatValue = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 2))
            strSelectionString = "Displaying PO " & IIf(intPOStatValue = 2, "Quantity", IIf(intPOStatValue = 1, "Value", "Count")) _
                & " for " & strValue1
            ' --------------------------------------------------------

            ' -- Load PO Statistics Type -----------------------------
            strXValue = "" : strYValue = "" : strJoinON = ""
            GetXValue_PO(intPOStatRow, strXValue, strJoinON)

            Select Case intPOStatValue
                Case 1               ' PO Value
                    strValue = "dbo.GetCurrConvRate( POHdr.CurrencyID, 1, " & _
                        " '" & CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.ID) & "', " & _
                        " '" & CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.ID) & "', " & _
                        " ISNULL(POItemHdr.ExtendedDt, ISNULL(POItemHdr.ConfirmDelDt, POHdr.ReciptDate)) )"
                    strYValue = " (POItemHdr.Qty*POItemHdr.Price) * " & strValue & ""
                Case 2                  ' PO Quantity
                    strYValue = "POItemHdr.Qty"
                Case Else                  ' PO Count
                    strYValue = "DISTINCT POHdr.pRowID"
            End Select
            ' -----------------------------------------------------------

            ' -- Columns ---------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 35, , , , strValue)
            If Val(strFilterCondition) > 0 Then
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " _
                    & IIf(Val(strFilterCondition) = 3, "Weekly", IIf(Val(strFilterCondition) = 11, "Yearly", IIf(Val(strFilterCondition) = 1, "Monthly", "Quarterly")))
                arrParamString(25) = strFilterCondition
            Else : arrParamString(25) = "11"   'Yearly
            End If

            ' -- Period ----------------------------------------------
            strValue1 = "" : strDtValue1 = "" : strDtValue2 = ""
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 51, strValue1, strDtValue1, strDtValue2, strValue)
            If strFilterCondition = "0" OrElse strFilterCondition = "" Then
                strFilterCondition = "2"
            End If
            If Val(strFilterCondition) > 0 And Trim(strDtValue1) <> "" And Trim(strDtValue2) <> "" Then
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue1) & ": " _
                    & Replace(Replace(CommonFxn.DateCheck.GetDateRange(strDtValue1, strDtValue2, 1), "period ", ""), "date ", "")
                strValue = ""
                Select Case Val(strFilterCondition)
                    Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(strFilterCondition = 99, "POHdr.recAddDt", IIf(strFilterCondition = 98, "POHdr.recDt", IIf(strFilterCondition = 2, "ISNULL(BuyerPODt,ISNULL(ReciptDate,POHdr.recAddDt))", "ISNULL(ReciptDate,POHdr.recAddDt)")))
                        sWhere = " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "

                    Case 11, 12, 13, 14, 15, 17, 18, 19
                        If strFilterCondition = 19 Then        ' 19 - Ship Date
                            strValue = "POItemHdr.ShipDt"
                        ElseIf strFilterCondition = 18 Then    ' 18 - Shipment Target Date
                            strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                        ElseIf strFilterCondition = 17 Then    ' 17 - ETD
                            strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                        ElseIf strFilterCondition = 15 Then    ' 15 - Latest Delivery Date
                            strValue = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                        ElseIf strFilterCondition = 14 Then    ' 14 - Ext. Delivery Date
                            strValue = "POItemHdr.ExtendedDt"
                        ElseIf strFilterCondition = 13 Then    ' 13 - Ex-Factory
                            strValue = "POItemHdr.ExFactory"
                        ElseIf strFilterCondition = 12 Then    ' 12 - Confirmed for
                            strValue = "POItemHdr.ConfirmDelDt"
                        Else                                        ' 11 - Delivery Date
                            strValue = "POItemHdr.DeliveryDt"
                        End If
                        sWhere = " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "

                    Case 16                     ' 16 - Shipment Planned for
                        sWhere = " And POItemHdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                            "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                            "   Where vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                            "       And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            "       And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " " & _
                            "   ) "

                    Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                        strValue = IIf(strFilterCondition = 26, "StartDt", IIf(strFilterCondition = 27, "EndDt", "TnAAddDt"))
                        sWhere = " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                            "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "       And POItemDtl." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " " & _
                            "   ) "

                    Case 30, 31, 32, 33, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                        strValue = "" : strValue1 = ""
                        If strFilterCondition < 50 Then
                            strValue = "EstimatedDt"
                            strValue1 &= " And POTnA.ActualDt is null "
                        Else
                            strValue = "ActualDt"
                        End If

                        If InStr("--31--51--", strFilterCondition) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000001' "
                        ElseIf InStr("--32--52--", strFilterCondition) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000002' "
                        ElseIf InStr("--33--53--", strFilterCondition) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000003' "
                        End If

                        sWhere = " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                            "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                            "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "       And POTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            "       And DateAdd(d, -1, POTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " " & _
                            "       " & strValue1 & " " & _
                            "   ) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Period -------------------------------------------

            arrParamString(30) = IIf(intPOStatValue = 1, 2, IIf(intPOStatValue = 0, 11, 6))  ' 2 = Local Currency, 0 = PO Count, 6 = Qty
            ' --------------------------------------------------------

            strValue = "[dbo].[CalculateFlexiDate](" & CommonFxn.DateCheck.GetStr2DateToSave(IIf(strDtValue1 = "", DateTime.Now.AddYears(-1).ToString("dd-MM-yyyy"), strDtValue1), 1) & ", " _
                   & " " & IIf(strValue = "Period", "ISNULL(BuyerPODt,ISNULL(ReciptDate,POHdr.recAddDt))", strValue) & ", " & Val(arrParamString(25)) & ", ##TYPE##)"

            ' == Build Query ============================================================================================
            ' -- Select Clause ------------------------------------------
            strQry = " Select " & strYValue & " As YValue1, " & strXValue & " As GroupName1," & _
                " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd " & _
                " From POMISSummary2 POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
                " " & strJoinON & " " & _
                " Where Convert(int, POHdr.POType) < 50 " & sWhere
            ' -----------------------------------------------------------

            ' -- Build Where Condition ----------------------------------
            BuildWhere_PO(strQry, dtSelCri)
            ' -----------------------------------------------------------

            ' == Build Main Query ============================================================================
            ' -- Top N -----------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 41, , , , strValue)
            If Val(strFilterCondition) > 0 Then
                strQry = "Select " & IIf(intPOStatValue < 1, "Count(t.YValue1)", "Sum(t.YValue1)") & " As YValue1, ##Date## t.GroupName1 " & _
                    " From (" & strQry & ")t " & _
                    " Where t.YDateStart <> ''" & _
                    " Group By GroupName1 ##Group## "

                strQry = "Select a.YValue1, a.YDateStart, a.YDateEnd, " & _
                    " Case When Dense_Rank() Over (Order by TotalValue Desc) > " & Val(strFilterCondition) & " Then '[Others]' Else a.GroupName1 End As GroupName1 " & _
                    " From " & _
                    " ( " & Replace(Replace(strQry, "##Date##", "t.YDateStart, t.YDateEnd,"), "##Group##", ", YDateStart, YDateEnd") & " ) a " & _
                    " Inner Join " & _
                    " ( " & Replace(Replace(Replace(strQry, "##Date##", ""), "YValue1", "TotalValue"), "##Group##", "") & " ) b " & _
                    " On a.GroupName1 = b.GroupName1 " & _
                    " Order By b.TotalValue Desc, GroupName1, YDateStart, YDateEnd"
            Else
                strQry = "Select " & IIf(intPOStatValue < 1, "Count(t.YValue1)", "Sum(t.YValue1)") & " As YValue1, t.YDateStart, t.YDateEnd, t.GroupName1 " & _
                    " From (" & strQry & ")t " & _
                    " Where t.YDateStart <> ''" & _
                    " Group By GroupName1, YDateStart, YDateEnd " & _
                    " Order By GroupName1, YDateStart, YDateEnd, YValue1 Desc"
            End If

            ds = CommonFxn.GetData(strQry)
            ' ================================================================================================

            If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
                showMsg()
            End If


            ' ----- Create Graph ---------------------------------------------------
            Dim chart As MISChart
            chart = New MISChart("MIS088", ds.Tables(0), arrParamString, 0, 450)
            MSChartPlaceholder.Controls.Add(chart.ChartControl)

            ' ----------------------------------------------------------------------
        End Sub
#End Region

#Region " Customer PO Growth Comparison "
        Private Sub ShowPOGrowthComparison()
            Dim strQry, strXValue, strYValue, strYValue2, strJoinON, strValue, strValue1, strDtValue1, strDtValue2, strFilterCondition, _
                strCompareDt1, strCompareDt2, strCYDt, strLYDt, sWhere, strDateField, strCur As String
            Dim dtSelCri As DataTable
            Dim arrParamString() As String = New String(120) {}

            strSelectionString = "" : strValue = "" : strValue1 = "" : sWhere = "" : strDateField = "" : strCYDt = "" : strLYDt = "" : strCompareDt2 = "" : strCompareDt1 = ""
            strYValue2 = "" : strCur = ""

            ' -- Initialize Variables --------------------------------
            dtSelCri = FrontObject.GetFormConfigObjectDetail("BUYEREASEDASHBOARD", "CS96")
            intPOStatRow = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 1, strValue1))
            ' Currency
            intPOStatValue = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 2))

            strSelectionString = "Purchase Order Growth Comparison " & IIf(intPOStatValue = 2, "Quantity", IIf(intPOStatValue = 1, "Value", "Count")) _
                & " for " & strValue1
            ' --------------------------------------------------------

            ' -- Load PO Statistics Type -----------------------------
            strXValue = "" : strYValue = "" : strJoinON = ""
            GetXValue_PO(intPOStatRow, strXValue, strJoinON)

            Select Case intPOStatValue
                Case 1                      ' US$
                    strYValue = " ISNULL(POMIS.Value,0) * ISNULL(gdCurr.ConvUS,1)"
                Case 2                      ' Rs.
                    strYValue = " ISNULL(POMIS.Value,0) * ISNULL(gdCurr.ConvINR,1)"
                Case Else                  ' PO Count
                    strYValue = "DISTINCT POHdr.pRowID"
            End Select
            ' -----------------------------------------------------------

            ' -- Currency Conversion -------------------------------------------
            strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & IIf(Val(intPOStatValue) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                "               And gdCurr1.ConvDate <= POMIS.Dt " & _
                "           Order by ConvDate Desc) "
            ' ------------------------------------------------------------------

            ' -- Report ----------------------------------------------
            strFilterCondition = intPOStatRow = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 33, strValue1))
            Select Case Val(strFilterCondition)
                Case 11                 ' Open Only
                    sWhere &= " And POMIS.Status = 0 "
                Case 50                 ' Cancelled POs only
                    sWhere &= " And POMIS.Status = 50 "
                Case 80                 ' CANCEL WITH SHORT SHIPMENT
                    sWhere &= " And POMIS.Status=65 And POMIS.Qty<POMIS.AQTY "
                Case 65                 ' Shipped Only
                    sWhere &= " And POMIS.Status = 65 "
                Case 75                 ' Shipped Only
                    sWhere &= " And POMIS.Status in (0,20,50,65)"
                Case Else               ' Total Business
                    sWhere &= " And POMIS.Status in (0,65) "
            End Select


            ' Compare With
            strCompareDt1 = FrontObject.GetFormConfigObjectDetail(dtSelCri, 52, strCompareDt2, strFilterCondition, strFilterCondition, strValue)
            strCompareDt1 = IIf(strCompareDt1 = "0" OrElse strCompareDt1 = "", DateTime.Now.AddYears(-2).ToString("dd-MM-yyyy"), strCompareDt1)
            strCompareDt2 = IIf(strCompareDt2 = "", DateTime.Now.AddYears(-1).ToString("dd-MM-yyyy"), strCompareDt2)

            arrParamString(1) = strCompareDt1
            arrParamString(4) = strCompareDt2

            ' CY, LY Orders Till
            strCYDt = FrontObject.GetFormConfigObjectDetail(dtSelCri, 53, strLYDt, strFilterCondition, strFilterCondition, strValue)
            strCYDt = IIf(strCYDt = "0" OrElse strCYDt = "", DateTime.Now.ToString("dd-MM-yyyy"), strCYDt)
            strLYDt = IIf(strLYDt = "", DateTime.Now.ToString("dd-MM-yyyy"), strLYDt)

            ' -- Period ----------------------------------------------
            strValue1 = "" : strDtValue1 = "" : strDtValue2 = ""
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 51, strValue1, strDtValue1, strDtValue2, strValue)
            strDtValue1 = IIf(strDtValue1 = "", DateTime.Now.AddYears(-1).ToString("dd-MM-yyyy"), strDtValue1)
            strDtValue2 = IIf(strDtValue2 = "", DateTime.Now.ToString("dd-MM-yyyy"), strDtValue2)

            arrParamString(2) = strDtValue1
            arrParamString(3) = strDtValue2

            If strFilterCondition = "0" OrElse strFilterCondition = "" Then
                strFilterCondition = "2"
            End If
            If Val(strFilterCondition) > 0 And Trim(strDtValue1) <> "" And Trim(strDtValue2) <> "" Then
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue1) & ": " _
                    & Replace(Replace(CommonFxn.DateCheck.GetDateRange(strDtValue1, strDtValue2, 1), "period ", ""), "date ", "")
                Select Case Val(strFilterCondition)
                    Case 1
                        strDateField = "POMIS.OrdBookDt"
                    Case 8
                        strDateField = "POItemHdr.ConfirmDelDt"
                    Case 9
                        strDateField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                    Case 3
                        strDateField = "POItemHdr.ExFactory"
                    Case 10
                        strDateField = "ISNULL(POItemHdr.DeliveryDt,'')"
                    Case Else       ' ALL
                        strDateField = "POMIS.Dt"
                End Select
                sWhere &= " And " & strDateField & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strCompareDt1, 1) & " " & _
                          "       And DateAdd(d, -1, " & strDateField & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "
            End If

            ' -- End - Period -------------------------------------------

            arrParamString(30) = intPOStatValue 'Value type - US$, Rs.
            ' --------------------------------------------------------

            If Trim(strLYDt) <> "" Then strValue = " AND DateAdd(d, -1, POMIS.OrdBookDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(strLYDt, 1) & " "
            If Trim(strCYDt) <> "" Then strValue1 = " AND DateAdd(d, -1, POMIS.OrdBookDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(strCYDt, 1) & " "

            ' == Build Query ============================================================================================
            ' -- Select Clause ------------------------------------------
            strQry = " Select " & _
                " YValue1 = (CASE When " & strDateField & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strCompareDt1, 1) & " " & _
                "                               And DateAdd(d, -1, " & strDateField & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strCompareDt2, 1) & " " & _
                "                   " & strValue & " " & _
                "                   Then " & strYValue & " Else 0 End), " & _
                " YValue2 = (CASE When " & strDateField & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                "                               And DateAdd(d, -1, " & strDateField & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " " & _
                "                   " & strValue1 & " " & _
                "                   Then " & strYValue & " Else 0 End), " & _
                " " & strXValue & " As GroupName1," & _
                " Convert(datetime,null) As YDateStart, Convert(datetime,null) As YDateEnd " & _
                " From POMISSummary2 POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
                " " & strJoinON & " " & _
                " Where Convert(int, POHdr.POType) < 50 " & sWhere
            ' -----------------------------------------------------------

            ' -- Build Where Condition ----------------------------------
            BuildWhere_PO(strQry, dtSelCri)
            ' -----------------------------------------------------------

            ' == Build Main Query ============================================================================

            strQry = "Select " & IIf(intPOStatValue < 1, "Count(t.YValue1)", "Sum(t.YValue1)") & " As YValue1, " & _
                " " & IIf(intPOStatValue < 1, "Count(t.YValue2)", "Sum(t.YValue2)") & " As YValue2, t.YDateStart, t.YDateEnd, t.GroupName1 " & _
                " From (" & strQry & ")t " & _
                " Where t.YValue1 + t.YValue2 > 0 " & _
                " Group By GroupName1, YDateStart, YDateEnd " & _
                " Order By GroupName1, YDateStart, YDateEnd, YValue1 Desc"


            ds = CommonFxn.GetData(strQry)
            ' ================================================================================================

            If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
                showMsg()
            End If

            ' ----- Create Graph ---------------------------------------------------
            Dim chart As MISChart
            chart = New MISChart("MIS089", ds.Tables(0), arrParamString, 0, 450)
            MSChartPlaceholder.Controls.Add(chart.ChartControl)

            ' ----------------------------------------------------------------------
        End Sub
#End Region

#Region " Commission Periodic Comparison "
        Private Sub ShowCommissionPeriodicComparison()
            Dim strQry, strXValue, strYValue, strJoinON, strValue, strValue1, strDtValue1, strDtValue2, strFilterCondition, sWhere As String
            Dim dtSelCri As DataTable
            Dim arrParamString() As String
            arrParamString = New String(120) {}
            Dim ChartType As Integer

            strSelectionString = "" : strValue = "" : strValue1 = "" : sWhere = ""
            ' -- Initialize Variables --------------------------------
            dtSelCri = FrontObject.GetFormConfigObjectDetail("BUYEREASEDASHBOARD", "CS93")

            intPOStatRow = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 1, strValue1))
            ' Currency
            intPOStatValue = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 2))
            strSelectionString = "Commission Periodic Comparison (##Total##) [" & strValue1 & "] wise"
            ' --------------------------------------------------------

            ' -- Chart Type ------------------------------------------
            ChartType = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 33))
            ' --------------------------------------------------------

            ' -- Load XValue Query -----------------------------
            strXValue = "" : strYValue = "" : strJoinON = ""
            GetXValue_PO(intPOStatRow, strXValue, strJoinON)

            strYValue = "((ISNULL(POMIS.NetValue,0) * POMIS.CommissionVendorPage) / 100) + ((ISNULL(POMIS.NetValue,0) * POMIS.CommissionCustomerPage) / 100)"
            strYValue = "(" & strYValue & ") * ##Cur## "
            ' -----------------------------------------------------------

            ' -- Columns ---------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 35, , , , strValue)
            If Val(strFilterCondition) > 0 Then
                'strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " _
                '& IIf(Val(strFilterCondition) = 3, "Weekly", IIf(Val(strFilterCondition) = 11, "Yearly", IIf(Val(strFilterCondition) = 1, "Monthly", "Quarterly")))
                arrParamString(25) = strFilterCondition
            Else : arrParamString(25) = "11"   'Yearly
            End If

            ' -- Period ----------------------------------------------
            strValue1 = "" : strDtValue1 = "" : strDtValue2 = ""
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 51, strValue1, strDtValue1, strDtValue2, strValue)

            If Trim(strDtValue1) = "" Or Trim(strDtValue2) = "" Then
                strDtValue1 = DateTime.Now.AddYears(-1).ToString("dd-MM-yyyy")
                strDtValue2 = DateTime.Now.ToString("dd-MM-yyyy")
            End If

            If Trim(strDtValue1) <> "" And Trim(strDtValue2) <> "" Then
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue1) & ": " _
                    & Replace(Replace(CommonFxn.DateCheck.GetDateRange(strDtValue1, strDtValue2, 1), "period ", ""), "date ", "")

                strValue = "POMIS.dt"
                sWhere = " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "
            End If
            ' -- End - Period -------------------------------------------

            ' -- Currency --------------------------------------------
            arrParamString(30) = intPOStatValue  ' 2 = Local Currency, 0 = Forex Currency
            ' --------------------------------------------------------

            '' -- Currency Conversion -------------------------------------------
            strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & IIf(Val(intPOStatValue) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                "               And gdCurr1.ConvDate <= POMIS.dt " & _
                "           Order by ConvDate Desc) "
            '' ------------------------------------------------------------------

            strValue = "[dbo].[CalculateFlexiDate](" & CommonFxn.DateCheck.GetStr2DateToSave(IIf(strDtValue1 = "", DateTime.Now.AddYears(-1).ToString("dd-MM-yyyy"), strDtValue1), 1) & ", " _
                   & " " & IIf(strValue = "Period", "ISNULL(BuyerPODt,ISNULL(ReciptDate,POHdr.recAddDt))", strValue) & ", " & Val(arrParamString(25)) & ", ##TYPE##)"


            ' == Build Query ============================================================================================
            ' -- Select Clause ------------------------------------------
            strQry = " Select " & Replace(strYValue, "##Cur##", If(intPOStatValue = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)")) & " As YValue1, " & strXValue & " As GroupName1," & _
                " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd " & _
                " From POMISCommissionSummary POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
                " " & strJoinON & " " & _
                " Where Convert(int, POHdr.POType) < 50 And Convert(int,POItemHdr.Status) Not In (50,20) " & _
                " " & sWhere
            ' -----------------------------------------------------------

            ' -- Build Where Condition ----------------------------------
            BuildWhere_PO(strQry, dtSelCri)
            ' -----------------------------------------------------------           

            ' == Build Main Query ============================================================================
            ' -- Top N -----------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 41, , , , strValue)
            If Val(strFilterCondition) > 0 Then
                Dim includeOther = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 61, , , , strValue))

                strQry = "Select Sum(t.YValue1) As YValue1, ##Date## t.GroupName1 " & _
                    " From (" & strQry & ")t " & _
                    " Where t.YDateStart <> ''" & _
                    " Group By GroupName1 ##Group## " & _
                    " Having Sum(t.YValue1) > 0"

                strQry = "Select Round(a.YValue1,0) As YValue1, " & IIf(ChartType <> 1, "a.YDateStart, a.YDateEnd, ", "") & _
                    " Case When Dense_Rank() Over (Order by TotalValue Desc) > " & Val(strFilterCondition) & " Then '[Others]' Else a.GroupName1 End As GroupName1, " & _
                    " Dense_Rank() Over (Order by TotalValue Desc) As [Rank] " & _
                    " From " & _
                    " ( " & Replace(Replace(strQry, "##Date##", "t.YDateStart, t.YDateEnd,"), "##Group##", ", YDateStart, YDateEnd") & " ) a " & _
                    " Inner Join " & _
                    " ( " & Replace(Replace(Replace(strQry, "##Date##", ""), "YValue1", "TotalValue"), "##Group##", "") & " ) b " & _
                    " On a.GroupName1 = b.GroupName1 "

                If includeOther < 1 Then
                    strQry = "Select Round(c.YValue1,0) As YValue1, c.GroupName1" & IIf(ChartType <> 1, ", c.YDateStart, c.YDateEnd ", "") & _
                        " From (" & strQry & ")c Where c.[Rank] <= " & Val(strFilterCondition) & ""
                End If

                'strQry = strQry & _
                '    " /*Order By Convert(int,Rank) Desc, YValue1 Desc, GroupName1" & IIf(ChartType <> 1, ", YDateStart, YDateEnd", "") & "*/"
            Else
                strQry = "Select Round(Sum(t.YValue1),0) As YValue1, t.GroupName1" & IIf(ChartType <> 1, ", t.YDateStart, t.YDateEnd ", "") & _
                    " From (" & strQry & ")t " & _
                    " Where t.YDateStart <> ''" & _
                    " Group By GroupName1" & IIf(ChartType <> 1, ", YDateStart, YDateEnd ", "") & _
                    " Having Sum(t.YValue1) > 0 " & _
                    " Order By YValue1 Desc, GroupName1 " & IIf(ChartType <> 1, ",YDateStart, YDateEnd ", "") & ""
            End If

            ds = CommonFxn.GetData(strQry)
            ' ================================================================================================

            If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
                showMsg()
            End If

            strSelectionString = Replace(strSelectionString, "##Total##", IIf(intPOStatValue = 1, Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)), Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))) & " " & Format(System.Math.Round(ds.Tables(0).Compute("Sum(YValue1)", ""), 0), "##,##,##,##0"))

            ' ----- Create Graph ---------------------------------------------------
            If ChartType = 1 Then   'Pie
                Dim dtFxn = New DataTableFxn(ds.Tables(0))
                Dim dtTemp = dtFxn.GroupByData("GroupName1", AggregateFunction.Sum, "YValue1")
                dtTemp.DefaultView.Sort = "YValue1 Desc"
                DisplayMSChart(dtTemp.DefaultView.ToTable(), False, Val(strFilterCondition))
            Else
                Dim chart As MISChart
                chart = New MISChart("MIS024C", ds.Tables(0), arrParamString, 0, 440, strSelectionString)
                MSChartPlaceholder.Controls.Add(chart.ChartControl)
            End If
            ' ----------------------------------------------------------------------
        End Sub
#End Region

#Region " Commission Periodic Projection "
        Private Sub ShowCommissionPeriodicProjection()
            Dim strQry, strXValue, strYValue, strJoinON, strValue, strValue1, strDtValue1, strDtValue2, strFilterCondition, sWhere As String
            Dim dtSelCri As DataTable
            Dim arrParamString() As String
            arrParamString = New String(120) {}
            Dim ChartType, CommissionFrom As Integer

            strSelectionString = "" : strValue = "" : strValue1 = "" : sWhere = ""
            ' -- Initialize Variables --------------------------------
            dtSelCri = FrontObject.GetFormConfigObjectDetail("BUYEREASEDASHBOARD", "CS94")

            intPOStatRow = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 1, strValue1))
            ' Currency
            intPOStatValue = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 2))
            strSelectionString = "Commission Periodic Projection (##Total##) [" & strValue1 & "] wise"
            ' --------------------------------------------------------

            ' -- Chart Type ------------------------------------------
            ChartType = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 33))
            ' --------------------------------------------------------

            ' -- Commission From -------------------------------------
            CommissionFrom = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 23))
            ' --------------------------------------------------------

            ' -- Load XValue Query -----------------------------
            strXValue = "" : strYValue = "" : strJoinON = ""
            GetXValue_PO(intPOStatRow, strXValue, strJoinON)

            'If intPOStatRow = 11 Then       'Customer
            '    CommissionFrom = 0
            'ElseIf intPOStatRow = 12 Then   ' Vendor
            '    CommissionFrom = 1
            'End If

            strYValue = "0"
            If CommissionFrom = 0 OrElse CommissionFrom = 2 Then
                strYValue &= " + (Case When ISNULL(POItemHdr.CustomerComAmtType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionCustomerPage) / 100) Else POItemHdr.CommissionCustomerPage End * ##Cur##)"
            End If
            If CommissionFrom > 0 Then
                strYValue &= " + (Case When ISNULL(POItemHdr.VendorComAmtType,0) = 0 Then ((ISNULL(POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price),0) * POItemHdr.CommissionVendorPage) / 100) Else POItemHdr.CommissionVendorPage End * ##Cur##)"
            End If
            ' -----------------------------------------------------------

            ' -- Columns ---------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 35, , , , strValue)
            If Val(strFilterCondition) > 0 Then
                'strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " _
                '& IIf(Val(strFilterCondition) = 3, "Weekly", IIf(Val(strFilterCondition) = 11, "Yearly", IIf(Val(strFilterCondition) = 1, "Monthly", "Quarterly")))
                arrParamString(25) = strFilterCondition
            Else : arrParamString(25) = "11"   'Yearly
            End If

            ' -- Period ----------------------------------------------
            strValue1 = "" : strDtValue1 = "" : strDtValue2 = ""
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 51, strValue1, strDtValue1, strDtValue2, strValue)
            If strFilterCondition = "" OrElse strFilterCondition = "0" Then
                strFilterCondition = "1"
            End If
            If Val(strFilterCondition) > 0 AndAlso Trim(strDtValue1) <> "" And Trim(strDtValue2) <> "" Then
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue1) & "" _
                    & Replace(Replace(CommonFxn.DateCheck.GetDateRange(strDtValue1, strDtValue2, 1), "period ", ""), "date ", "")
                strValue = ""
                Select Case Val(strFilterCondition)
                    Case 1          ' Order Booking Date - Receipt Period
                        strValue = "POHdr.ReciptDate"
                    Case 2          ' Delivery Date
                        strValue = "ISNULL(POItemHdr.ETD, POItemHdr.ConfirmDelDt)"
                    Case 3          ' Commission Date
                        strValue = "ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)"

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                sWhere = " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                           " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "
            Else
                strValue = "ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recAddDt))"
            End If
            ' -- End - Period -------------------------------------------

            ' -- Currency --------------------------------------------
            arrParamString(30) = intPOStatValue  ' 2 = Local Currency, 0 = Forex Currency
            ' --------------------------------------------------------

            '' -- Currency Conversion -------------------------------------------
            strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & IIf(Val(intPOStatValue) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                "               And gdCurr1.ConvDate <= " & strValue & " " & _
                "           Order by ConvDate Desc) "
            '' ------------------------------------------------------------------

            strValue = "[dbo].[CalculateFlexiDate](" & CommonFxn.DateCheck.GetStr2DateToSave(IIf(strDtValue1 = "", DateTime.Now.AddYears(-1).ToString("dd-MM-yyyy"), strDtValue1), 1) & ", " _
                   & " " & IIf(strValue = "Period", "ISNULL(BuyerPODt,ISNULL(ReciptDate,POHdr.recAddDt))", strValue) & ", " & Val(arrParamString(25)) & ", ##TYPE##)"


            ' == Build Query ============================================================================================
            ' -- Select Clause ------------------------------------------
            strQry = " Select " & Replace(strYValue, "##Cur##", If(intPOStatValue = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)")) & " As YValue1, " & strXValue & " As GroupName1," & _
                " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd " & _
                " From POHdr " & _
                " INNER JOIN POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                " " & strJoinON & " " & _
                " Where Convert(int, POHdr.POType) < 50 And Convert(int,POItemHdr.Status) Not In ('50','20') And CONVERT(int,POHdr.Status) Not In ('50','20') " & _
                " " & sWhere
            ' -----------------------------------------------------------

            ' -- Build Where Condition ----------------------------------
            BuildWhere_PO(strQry, dtSelCri)
            ' -----------------------------------------------------------           

            ' == Build Main Query ============================================================================
            ' -- Top N -----------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 41, , , , strValue)
            If Val(strFilterCondition) > 0 Then
                Dim includeOther = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 61, , , , strValue))

                strQry = "Select Sum(t.YValue1) As YValue1, ##Date## t.GroupName1 " & _
                    " From (" & strQry & ")t " & _
                    " Where t.YDateStart <> ''" & _
                    " Group By GroupName1 ##Group## " & _
                    " Having Sum(t.YValue1) > 0"

                strQry = "Select Round(a.YValue1,0) As YValue1, " & IIf(ChartType <> 1, "a.YDateStart, a.YDateEnd, ", "") & _
                    " Case When Dense_Rank() Over (Order by TotalValue Desc) > " & Val(strFilterCondition) & " Then '[Others]' Else a.GroupName1 End As GroupName1, " & _
                    " Dense_Rank() Over (Order by TotalValue Desc) As [Rank] " & _
                    " From " & _
                    " ( " & Replace(Replace(strQry, "##Date##", "t.YDateStart, t.YDateEnd,"), "##Group##", ", YDateStart, YDateEnd") & " ) a " & _
                    " Inner Join " & _
                    " ( " & Replace(Replace(Replace(strQry, "##Date##", ""), "YValue1", "TotalValue"), "##Group##", "") & " ) b " & _
                    " On a.GroupName1 = b.GroupName1 "

                If includeOther < 1 Then
                    strQry = "Select Round(c.YValue1,0) As YValue1, c.GroupName1" & IIf(ChartType <> 1, ", c.YDateStart, c.YDateEnd ", "") & _
                        " From (" & strQry & ")c Where c.[Rank] <= " & Val(strFilterCondition) & ""
                End If

                'strQry = strQry & _
                '    " /*Order By Convert(int,Rank) Desc, YValue1 Desc, GroupName1" & IIf(ChartType <> 1, ", YDateStart, YDateEnd", "") & "*/"
            Else
                strQry = "Select Round(Sum(t.YValue1),0) As YValue1, t.GroupName1" & IIf(ChartType <> 1, ", t.YDateStart, t.YDateEnd ", "") & _
                    " From (" & strQry & ")t " & _
                    " Where t.YDateStart <> ''" & _
                    " Group By GroupName1" & IIf(ChartType <> 1, ", YDateStart, YDateEnd ", "") & _
                    " Having Sum(t.YValue1) > 0 " & _
                    " Order By YValue1 Desc, GroupName1 " & IIf(ChartType <> 1, ",YDateStart, YDateEnd ", "") & ""
            End If

            ds = CommonFxn.GetData(strQry)
            ' ================================================================================================

            If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
                showMsg()
            End If

            strSelectionString = Replace(strSelectionString, "##Total##", IIf(intPOStatValue = 1, Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)), Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))) & " " & Format(System.Math.Round(ds.Tables(0).Compute("Sum(YValue1)", ""), 0), "##,##,##,##0"))

            ' ----- Create Graph ---------------------------------------------------
            If ChartType = 1 Then   'Pie
                Dim dtFxn = New DataTableFxn(ds.Tables(0))
                Dim dtTemp = dtFxn.GroupByData("GroupName1", AggregateFunction.Sum, "YValue1")
                dtTemp.DefaultView.Sort = "YValue1 Desc"
                DisplayMSChart(dtTemp.DefaultView.ToTable(), False, Val(strFilterCondition), 850, 450)
            Else
                Dim chart As MISChart
                chart = New MISChart("MIS025C", ds.Tables(0), arrParamString, 0, 440, strSelectionString)
                MSChartPlaceholder.Controls.Add(chart.ChartControl)
            End If
            ' ----------------------------------------------------------------------
        End Sub
#End Region

#Region " Commission Receipt Periodic Comparison "
        Private Sub ShowCommissionReceiptPeriodicComparison()
            Dim strQry, strXValue, strYValue, strJoinON, strValue, strValue1, strDtValue1, strDtValue2, strFilterCondition, sWhere As String
            Dim dtSelCri As DataTable
            Dim arrParamString() As String
            arrParamString = New String(120) {}
            Dim ChartType As Integer

            strSelectionString = "" : strValue = "" : strValue1 = "" : sWhere = ""
            ' -- Initialize Variables --------------------------------
            dtSelCri = FrontObject.GetFormConfigObjectDetail("BUYEREASEDASHBOARD", "CS95")

            intPOStatRow = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 1, strValue1))
            ' Currency
            intPOStatValue = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 2))
            strSelectionString = "Commission Receipt Periodic Comparison (##Total##) [" & strValue1 & "] wise"
            ' --------------------------------------------------------

            ' -- Chart Type ------------------------------------------
            ChartType = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 33))
            ' --------------------------------------------------------

            ' -- Load XValue Query -----------------------------
            strXValue = "" : strYValue = "" : strJoinON = ""
            GetXValue_PO(intPOStatRow, strXValue, strJoinON, True, sWhere)

            strYValue = "RcptDtl.RcptAmount * ##Cur##"
            ' -----------------------------------------------------------

            ' -- Columns ---------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 35, , , , strValue)
            If Val(strFilterCondition) > 0 Then
                'strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " _
                '& IIf(Val(strFilterCondition) = 3, "Weekly", IIf(Val(strFilterCondition) = 11, "Yearly", IIf(Val(strFilterCondition) = 1, "Monthly", "Quarterly")))
                arrParamString(25) = strFilterCondition
            Else : arrParamString(25) = "11"   'Yearly
            End If

            ' -- Period ----------------------------------------------
            strValue1 = "" : strDtValue1 = "" : strDtValue2 = ""
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 51, strValue1, strDtValue1, strDtValue2, strValue)
            If strFilterCondition = "" OrElse strFilterCondition = "0" Then
                strFilterCondition = "1"
            End If
            If Val(strFilterCondition) > 0 AndAlso Trim(strDtValue1) <> "" And Trim(strDtValue2) <> "" Then
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue1) & "" _
                    & Replace(Replace(CommonFxn.DateCheck.GetDateRange(strDtValue1, strDtValue2, 1), "period ", ""), "date ", "")

                strValue = "RcptHdr.RcptDt"
                sWhere &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                           " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "
            Else
                strValue = "RcptHdr.RcptDt"
            End If
            ' -- End - Period -------------------------------------------

            ' -- Currency --------------------------------------------
            arrParamString(30) = intPOStatValue  ' 2 = Local Currency, 0 = Forex Currency
            ' --------------------------------------------------------

            '' -- Currency Conversion -------------------------------------------
            strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(RcptHdr.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & IIf(Val(intPOStatValue) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                "               And gdCurr1.ConvDate <= " & strValue & " " & _
                "           Order by ConvDate Desc) "
            '' ------------------------------------------------------------------

            strValue = "[dbo].[CalculateFlexiDate](" & CommonFxn.DateCheck.GetStr2DateToSave(IIf(strDtValue1 = "", DateTime.Now.AddYears(-1).ToString("dd-MM-yyyy"), strDtValue1), 1) & ", " _
                   & " " & IIf(strValue = "Period", "RcptHdr.RcptDt", strValue) & ", " & Val(arrParamString(25)) & ", ##TYPE##)"


            ' == Build Query ============================================================================================
            ' -- Select Clause ------------------------------------------
            strQry = " Select Distinct " & Replace(strYValue, "##Cur##", If(intPOStatValue = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)")) & " As YValue1, " & strXValue & " As GroupName1," & _
                " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd, " & _
                " RcptHdr.pRowID As RcptID, InvHdr.pRowID As InvHdrId" & _
                " From DnRcptDtl RcptDtl " & _
                " INNER JOIN DnRcptHdr RcptHdr on RcptHdr.pRowID=RcptDtl.RcptHdrID  " & _
                " INNER JOIN DNDtl ON  DnDtl.pRowId=RcptDtl.DnDtlID" & _
                " INNER JOIN DNHdr ON DNHdr.pRowID = DNDtl.DNHdrID " & _
                " INNER JOIN InvoiceHdr InvHdr ON InvHdr.pRowID = DNDtl.InvHdrId " & _
                " INNER JOIN DNInvoiceDtl dn on dn.AssociateTypeID = RcptHdr.AssociateTypeID And dn.AssoID = RcptHdr.AssoID And dn.InvHdrID = InvHdr.pRowID  " & _
                " INNER JOIN AssoHeader Asso On Asso.pRowID = RcptHdr.AssoID " & _
                " Left Join InvoicePODtl InvPO On InvPO.InvHdrID = InvHdr.pRowID " & _
                " Left Join POItemHdr ON POItemHdr.pRowID = InvPO.POItemHdrID " & _
                " Left Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " Left Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " " & strJoinON & " " & _
                " Where Convert(int, POHdr.POType) < 50 And Convert(int,POItemHdr.Status) Not In (50,20) " & _
                " " & sWhere
            ' -----------------------------------------------------------

            ' -- Build Where Condition ----------------------------------
            BuildWhere_PO(strQry, dtSelCri)
            ' -----------------------------------------------------------           

            ' == Build Main Query ============================================================================
            ' -- Top N -----------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 41, , , , strValue)
            If Val(strFilterCondition) > 0 Then
                Dim includeOther = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 61, , , , strValue))

                strQry = "Select Sum(t.YValue1) As YValue1, ##Date## t.GroupName1 " & _
                    " From (" & strQry & ")t " & _
                    " Where t.YDateStart <> ''" & _
                    " Group By GroupName1 ##Group## " & _
                    " Having Sum(t.YValue1) > 0"

                strQry = "Select Round(a.YValue1,0) As YValue1, " & IIf(ChartType <> 1, "a.YDateStart, a.YDateEnd, ", "") & _
                    " Case When Dense_Rank() Over (Order by TotalValue Desc) > " & Val(strFilterCondition) & " Then '[Others]' Else a.GroupName1 End As GroupName1, " & _
                    " Dense_Rank() Over (Order by TotalValue Desc) As [Rank] " & _
                    " From " & _
                    " ( " & Replace(Replace(strQry, "##Date##", "t.YDateStart, t.YDateEnd,"), "##Group##", ", YDateStart, YDateEnd") & " ) a " & _
                    " Inner Join " & _
                    " ( " & Replace(Replace(Replace(strQry, "##Date##", ""), "YValue1", "TotalValue"), "##Group##", "") & " ) b " & _
                    " On a.GroupName1 = b.GroupName1 "

                If includeOther < 1 Then
                    strQry = "Select Round(c.YValue1,0) As YValue1, c.GroupName1" & IIf(ChartType <> 1, ", c.YDateStart, c.YDateEnd ", "") & _
                        " From (" & strQry & ")c Where c.[Rank] <= " & Val(strFilterCondition) & ""
                End If

                'strQry = strQry & _
                '    " /*Order By Convert(int,Rank) Desc, YValue1 Desc, GroupName1" & IIf(ChartType <> 1, ", YDateStart, YDateEnd", "") & "*/"
            Else
                strQry = "Select Round(Sum(t.YValue1),0) As YValue1, t.GroupName1" & IIf(ChartType <> 1, ", t.YDateStart, t.YDateEnd ", "") & _
                    " From (" & strQry & ")t " & _
                    " Where t.YDateStart <> ''" & _
                    " Group By GroupName1" & IIf(ChartType <> 1, ", YDateStart, YDateEnd ", "") & _
                    " Having Sum(t.YValue1) > 0 " & _
                    " Order By YValue1 Desc, GroupName1 " & IIf(ChartType <> 1, ",YDateStart, YDateEnd ", "") & ""
            End If

            ds = CommonFxn.GetData(strQry)
            ' ================================================================================================

            If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
                showMsg()
            End If

            strSelectionString = Replace(strSelectionString, "##Total##", IIf(intPOStatValue = 1, Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)), Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))) & " " & System.Math.Round(ds.Tables(0).Compute("Sum(YValue1)", ""), 0))

            ' ----- Create Graph ---------------------------------------------------
            If ChartType = 1 Then   'Pie
                Dim dtFxn = New DataTableFxn(ds.Tables(0))
                Dim dtTemp = dtFxn.GroupByData("GroupName1", AggregateFunction.Sum, "YValue1")
                dtTemp.DefaultView.Sort = "YValue1 Desc"
                DisplayMSChart(dtTemp.DefaultView.ToTable(), False, Val(strFilterCondition))
            Else
                Dim chart As MISChart
                chart = New MISChart("MIS026C", ds.Tables(0), arrParamString, 0, 440, strSelectionString)
                MSChartPlaceholder.Controls.Add(chart.ChartControl)
            End If
            ' ----------------------------------------------------------------------
        End Sub
#End Region

#Region " Invoice Statistics Data Load "
        Private Sub ShowInvoiceStaistics()
            Dim strQry, strXValue, strYValue, strJoinON, strValue1, strValue, sWhere, sView, strFilterCondition, strDtValue1, strDtValue2 As String
            Dim dtSelCri As DataTable
            strSelectionString = "" : strValue = "" : strValue1 = "" : strJoinON = "" : sWhere = "" : sView = "" : strFilterCondition = ""

            dtSelCri = FrontObject.GetFormConfigObjectDetail("BUYEREASEDASHBOARD", "CS92")

            'GroupBy Case
            intPOStatRow = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 1, strValue1))

            'Count Type(Value,Count)
            intPOStatValue = Val(FrontObject.GetFormConfigObjectDetail(dtSelCri, 2))

            'Customer~11|Customer Department~12|Customer Country~13|Buyer~14|Vendor~15|Vendor Contact~16|Vendor Zone~17|Division~18|M R~22|L R~24|Season~26|Price Term~28|Payment Term~30|Product~32|Product Category~34|Product Sub Category~36|PO Level~38
            Select Case intPOStatRow
                Case 0           ' Customer and Vendor
                    strValue1 = ""
                    strXValue = "  "
                Case 12           ' Vendor
                    strValue1 = "Vendor"
                    strXValue = " ISNULL(fk0.DisplayName,'[Vendor not Specified]') "
                    strJoinON &= " Left Join AssoHeader fk0 on fk0.pRowID = Inv.VendorID "
                Case 13           ' Company
                    strValue1 = "Company"
                    strXValue = "ISNULL(fk0.DisplayName,'[Company not Specified]')"
                    strJoinON &= " Left Join AssoHeader fk0 on fk0.pRowID = Inv.CompanyID "
                Case 15           ' POL
                    strValue1 = "POL"
                    strXValue = "ISNULL(Pol.MainDescr,'[POL not Specified]')"
                    strJoinON &= " Left Join GenMst Pol on Pol.pGenRowID = Inv.PortOfLoading and Pol.GenID ='177' "
                Case 16           ' POD
                    strValue1 = "POD"
                    strXValue = "ISNULL(Pol.MainDescr,'[POD not Specified]')"
                    strJoinON &= " Left Join GenMst Pol on Pol.pGenRowID = Inv.PortOfDischarge and Pol.GenID ='177' "
                Case 18           ' Team
                    strValue1 = "Team"
                    strXValue = "ISNULL(fk0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                    strJoinON &= " Left Join TeamHdr fk0 on fk0.pRowID = ISNULL(dbo.getPOIdsFromInvoice(Inv.InvHdrID,'Team'),'') "
                Case 22           ' M R
                    strValue1 = "M R"
                    strXValue = "ISNULL(fk0.UserName,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")), "'", "''") & " not Specified]')"
                    strJoinON &= " Left Join SubTeamHeader fk0 on fk0.pRowID = ISNULL(dbo.getPOIdsFromInvoice(Inv.InvHdrID,'MR'),'')"
                Case 24           ' L R
                    strValue1 = "L R"
                    strXValue = "ISNULL(fk0.UserName,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")), "'", "''") & " not Specified]')"
                    strJoinON &= " Left Join SubTeamHeader fk0 on fk0.pRowID = Inv.LRID "
                Case 26           ' Season
                    strValue1 = "Season"
                    strXValue = "ISNULL(fk0.MainDescr,'[Season not Specified]') "
                    strJoinON &= "Left Join GenMst fk0 on fk0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(Inv.InvHdrID,'Season'),'') "
                Case 28           ' Price Term
                    strValue1 = "Price Term"
                    strXValue = "ISNULL(fk0.MainDescr,'[Price Term not Specified]')"
                    strJoinON &= "Left Join GenMst fk0 on fk0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(Inv.InvHdrID,'PriceTerms'),'') "
                Case 30           ' Payment Term
                    strValue1 = "Payment Term"
                    strXValue = "ISNULL(fk0.MainDescr,'[Price Term not Specified]') "
                    strJoinON &= "Left Join GenMst fk0 on fk0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(Inv.InvHdrID,'PaymentTerms'),'') "
                Case 32           ' Product
                    strValue1 = "Product"
                    strXValue = "ISNULL(fk1.MainDescr,'[Product not Specified]') "
                    strJoinON &= "Left Join GenMst fk1 on fk1.pGenRowID =ISNULL(dbo.getPOIdsFromInvoice(Inv.InvHdrID,'Product'),'')"

                Case 34           ' Product Cat
                    strValue1 = "Product Cat"
                    strXValue = "ISNULL(fk3.MainDescr,'[Product Category not Specified]') "
                    strJoinON &= "Left Join GenMst fk1 on fk1.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(Inv.InvHdrID,'Product'),'') "
                    strJoinON &= "Left Join GenMst fk2 on fk2.pGenRowID = fk1.chrVal3 "
                    strJoinON &= "Left Join GenMst fk3 on fk3.pGenRowID = fk2.chrVal1 "
                Case 36           ' Product Sub Cat
                    strValue1 = "Product Sub Cat"
                    strXValue = "ISNULL(fk2.MainDescr,'[Product Sub-Category not Specified]') "
                    strJoinON &= "Left Join GenMst fk1 on fk1.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(Inv.InvHdrID,'Product'),'') "
                    strJoinON &= "Left Join GenMst fk2 on fk2.pGenRowID = fk1.chrVal3"
                    strJoinON &= "Left Join GenMst fk3 on fk3.pGenRowID = fk2.chrVal1 "
                Case 38           ' PO Level
                    strValue1 = "PO Level"
                    strXValue = "ISNULL(fk0.MainDescr,'[PO Level not Specified]')"
                    strJoinON &= "Left Join GenMst fk0 on fk0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(Inv.InvHdrID,'POLevel'),'')"
                Case Else         'Customer
                    strValue1 = "Customer"
                    strXValue = "ISNULL(fk0.DisplayName,'[Customer not Specified]')"
                    strJoinON &= " Left Join AssoHeader fk0 on fk0.pRowID = Inv.CustomerID "
            End Select

            strSelectionString = "Commercail Invoice " & IIf(intPOStatValue = 1, "Value", "Count") _
                & " for " & strValue1

            'Where Condition Start'Where Condition Start'Where Condition Start'Where Condition Start'Where Condition Start
            ' -- Customer -----------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 4, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                sWhere &= " And InvHdr.CustomerID = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- Vendor -------------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 11, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                sWhere &= " And InvHdr.VendorID = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- Company ------------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 12, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                sWhere &= " And InvHdr.CompanyID = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- Order Status ----------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 31, , , , strValue)
            Select Case Val(strFilterCondition)
                Case 0                  ' 0 - Open
                    sWhere &= " And Convert(int,InvHdr.Status) =0  "
                    strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": Open"
                Case 20                 ' 20 - Ready
                    sWhere &= " And Convert(int,InvHdr.Status) = 20 "
                    strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": Ready"
                Case 50                  ' 50 - Cancelled
                    sWhere &= " And Convert(int,InvHdr.Status) = 50  "
                    strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": Cancelled"
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- Period ----------------------------------------------
            strValue1 = "" : strDtValue1 = "" : strDtValue2 = ""
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 51, strValue1, strDtValue1, strDtValue2, strValue)
            If Val(strFilterCondition) > 0 And Trim(strDtValue1) <> "" And Trim(strDtValue2) <> "" Then
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue1) & ": " _
                    & Replace(Replace(CommonFxn.DateCheck.GetDateRange(strDtValue1, strDtValue2, 1), "period ", ""), "date ", "")
                strValue = ""
                Select Case Val(strFilterCondition)
                    Case 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(strFilterCondition = 99, "recAddDt", IIf(strFilterCondition = 98, "recDt", "InvDt"))
                        sWhere &= " And InvHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            " And DateAdd(d, -1, InvHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "
                    Case 1
                        strValue = "InvDt"
                        sWhere &= " And InvHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue1, 1) & " " & _
                            " And DateAdd(d, -1, InvHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(strDtValue2, 1) & " "
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Period ----------------------------------------

            'Where Condition End'Where Condition End'Where Condition End'Where Condition End'Where Condition End


            Select Case intPOStatValue
                Case 1               ' PO Value
                    strValue = "dbo.GetCurrConvRate(Inv.CurrencyID, 1, " & _
                        " '" & CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.ID) & "', " & _
                        " '" & CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.ID) & "', " & _
                        " InvDt.InvDt"
                    strYValue = "SUM( (Inv.InvAmount) * " & strValue & ")"
                    strYValue = "SUM(Inv.InvAmount) "

                    sView = InvoiceView(intPOStatValue, sWhere, 0) 'View

                Case Else                  ' PO Count
                    strYValue = "Count(DISTINCT Inv.INvHDrId)"
                    sView = InvoiceView(intPOStatValue, sWhere, 0) 'View

            End Select
            ' -----------------------------------------------------------

            ''/ strSelectionString = ""

            ' -- Select Clause ------------------------------------------


            strQry = " Select " & strXValue & " As GroupName1, " & strYValue & " As YValue1 " & _
                " From (" & sView & ") As Inv " & _
                " " & strJoinON & " " & _
                " "
            ' -----------------------------------------------------------

            strQry &= " Group By " & strXValue & " Order By " & strYValue & " Desc "

            ds = CommonFxn.GetData(strQry)

            ' -- Display Chart ------------------------------------------
            DisplayMSChart(ds.Tables(0))
            ' -----------------------------------------------------------
        End Sub
        Private Function InvoiceView(ByVal iValueORCount As Integer, ByVal sWhere As String, Optional ByVal iPOJoin As Integer = 0) As String


            InvoiceView = ""
            If iValueORCount = 1 Then
                InvoiceView = " Select InvDtl.INvHDrId,InvHdr.InvDt,Isnull(InvHdr.CurrencyID,'') AS CurrencyID, " & _
                         "Sum(InvHdr.vInvoiceValue)as  InvAmount,InvHdr.CustomerID " & _
                         ",InvHdr.VendorID,InvHdr.CompanyID,InvHdr.PortOfLoading,InvHdr.PortOfDischarge, " & _
                         "InvHdr.LRID,InvHdr.Status from InvoiceHdr InvHdr " & _
                         " Inner Join  InvoicePODtl InvDtl on InvDtl.INvHDrId=InvHdr.pRowID "
                InvoiceView &= " Where 1=1 " & sWhere
                InvoiceView &= " Group by InvDtl.INvHDrId,InvHdr.InvDt,CurrencyID,vInvoiceValue,CustomerID," & _
                    "InvHdr.VendorID,InvHdr.CompanyID,InvHdr.PortOfLoading,InvHdr.PortOfDischarge,InvHdr.LRID,InvHdr.Status "

            Else
                InvoiceView = " " & _
                    " Select InvDtl.INvHDrId,InvHdr.InvDt,Isnull(InvHdr.CurrencyID,'') AS CurrencyID,InvHdr.CustomerID " & _
                    " ,InvHdr.VendorID,InvHdr.CompanyID,InvHdr.PortOfLoading,InvHdr.PortOfDischarge,InvHdr.LRID,InvHdr.Status " & _
                    " from InvoiceHdr InvHdr " & _
                    " Inner Join  InvoicePODtl InvDtl on InvDtl.INvHDrId=InvHdr.pRowID " & _
                    ""
                InvoiceView &= " Where 1=1 " & sWhere
            End If

        End Function

#End Region

#Region " Support Functions "
        Private Sub GetXValue_PO(ByVal XValueType As Integer, ByRef strXValue As String, ByRef strJoinON As String, Optional ByVal ForDnReceipt As Boolean = False, Optional ByRef strXValWhere As String = "")
            If ForDnReceipt Then
                Select Case XValueType
                    Case 12           ' Vendor
                        strXValue = "ISNULL(fk0.DisplayName,'[Vendor not Specified]')"
                        strJoinON &= " Left Join AssoHeader fk0 on fk0.pRowID = RcptHdr.AssoID "
                        strXValWhere &= " And Convert(int,RcptHdr.AssociateTypeID) = 2 "
                        Return
                    Case 11           ' Customer
                        strXValue = "ISNULL(fk0.DisplayName,'[Customer not Specified]')"
                        strJoinON &= " Left Join AssoHeader fk0 on fk0.pRowID = RcptHdr.AssoID "
                        strXValWhere &= " And Convert(int,RcptHdr.AssociateTypeID) = 1 "
                        Return
                End Select
            End If
            Select Case XValueType
                Case 10           ' Buyer
                    strXValue = "ISNULL(fk0.DisplayName,'[Buyer not Specified]')"
                    strJoinON &= " Left Join AssoContact fk0 on fk0.pRowID = POHdr.BuyerID "

                Case 12           ' Vendor
                    strXValue = "ISNULL(fk0.DisplayName,'[Vendor not Specified]')"
                    strJoinON &= " Left Join AssoHeader fk0 on fk0.pRowID = POHdr.VendorID "

                Case 21           ' Team
                    strXValue = "ISNULL(fk0.TeamDescr,'[Team not Specified]')"
                    strJoinON &= " Left Join TeamHdr fk0 on fk0.pRowID = POHdr.TeamID "

                Case 22           ' M R
                    strXValue = "ISNULL(fk0.UserName,'[MR not Specified]')"
                    strJoinON &= " Left Join SubTeamHeader fk0 on fk0.pRowID = POHdr.MRTeam "

                Case 23           ' Q R
                    strXValue = "ISNULL(fk0.UserName,'[QR not Specified]')"
                    strJoinON &= " Left Join SubTeamHeader fk0 on fk0.pRowID = POHdr.QRID "

                Case 24           ' L R
                    strXValue = "ISNULL(fk0.UserName,'[LR not Specified]')"
                    strJoinON &= " Left Join SubTeamHeader fk0 on fk0.pRowID = POHdr.LRID "

                Case 25           ' Q P A
                    strXValue = "ISNULL(fk0.UserName,'[QPA not Specified]')"
                    strJoinON &= " Left Join SubTeamHeader fk0 on fk0.pRowID = POHdr.QPAID "

                Case 26           ' Season
                    strXValue = "ISNULL(fk0.MainDescr,'[Season not Specified]')"
                    strJoinON &= " Left Join GenMst fk0 on fk0.pGenRowID = POHdr.SeasonID "

                Case 31           ' Product Category
                    strXValue = "ISNULL(fk3.MainDescr,'[Product Category not Specified]')"
                    strJoinON &= " Left Join ItemMst fk0 on fk0.pRowID = POItemHdr.ItemID " & _
                        " Left Join GenMst fk1 on fk1.pGenRowID = fk0.ProdID " & _
                        " Left Join GenMst fk2 on fk2.pGenRowID = fk1.chrVal3 " & _
                        " Left Join GenMst fk3 on fk3.pGenRowID = fk2.chrVal1 "

                Case 33           ' Product
                    strXValue = "ISNULL(fk1.MainDescr,'[Product not Specified]')"
                    strJoinON &= " Left Join ItemMst fk0 on fk0.pRowID = POItemHdr.ItemID " & _
                        " Left Join GenMst fk1 on fk1.pGenRowID = fk0.ProdID "

                Case 34           ' Production Route
                    strXValue = "ISNULL(fk1.ProdRoute,'[Production Route not Specified]')"
                    strJoinON &= " Left Join ItemMst fk0 on fk0.pRowID = POItemHdr.ItemID " & _
                        " left join TnAMasterRoute fk1 on fk1.pRowID = fk0.TnAID "

                Case 35           ' Base Material
                    strXValue = "ISNULL(fk1.ItemDescr,'[Base Material not Specified]')"
                    strJoinON &= " Left Join ItemMst fk0 on fk0.pRowID = POItemHdr.ItemID " & _
                        " left join vwMaterialMst fk1 on fk1.pRowID = fk0.BaseMatID "

                Case 36           ' Base Material Category
                    strXValue = "ISNULL(fk1.CategoryDs,'[Material Category not Specified]')"
                    strJoinON &= " Left Join ItemMst fk0 on fk0.pRowID = POItemHdr.ItemID " & _
                        " left join vwMaterialMst fk1 on fk1.pRowID = fk0.BaseMatID "

                Case 37           ' Composition
                    strXValue = "ISNULL(fk1.MainDescr,'[Composition not Specified]')"
                    strJoinON &= " Left Join ItemMst fk0 on fk0.pRowID = POItemHdr.ItemID " & _
                        " Left Join GenMst fk1 on fk1.pGenRowID = fk0.ComposID "

                Case 38           ' Quota Category
                    strXValue = "ISNULL(fk1.MainDescr,'[Quota Category not Specified]')"
                    strJoinON &= " Left Join ItemMst fk0 on fk0.pRowID = POItemHdr.ItemID " & _
                        " Left Join GenMst fk1 on fk1.pGenRowID = fk0.QCatgID "

                Case 41           ' Ship Via
                    strXValue = "ISNULL(fk0.MainDescr,'[Ship Via not Specified]')"
                    strJoinON &= " Left Join GenMst fk0 on fk0.pGenRowID = POItemHdr.ShipModeID "

                Case 42           ' Port of Loading
                    strXValue = "ISNULL(fk0.MainDescr,'[Port of Loading not Specified]')"
                    strJoinON &= " Left Join GenMst fk0 on fk0.pGenRowID = POItemHdr.PortofLoadingID "

                Case 43           ' Port of Discharge
                    strXValue = "ISNULL(fk0.MainDescr,'[Port of Discharge Via not Specified]')"
                    strJoinON &= " Left Join GenMst fk0 on fk0.pGenRowID = POItemHdr.PortOfDischargeID "

                Case 46           ' Price Term
                    strXValue = "ISNULL(fk0.MainDescr,'[Price Term not Specified]')"
                    strJoinON &= " Left Join GenMst fk0 on fk0.pGenRowID = POHdr.PriceTermID "

                Case 47           ' Payment Term
                    strXValue = "ISNULL(fk0.MainDescr,'[Payment Term not Specified]')"
                    strJoinON &= " Left Join GenMst fk0 on fk0.pGenRowID = POHdr.PaymentID "

                Case 48           ' Shipment Terms
                    strXValue = "ISNULL(fk0.MainDescr,'[Shipment Terms Via not Specified]')"
                    strJoinON &= " Left Join GenMst fk0 on fk0.pGenRowID = POHdr.ShipmentTerms "

                Case 49           ' Company
                    strXValue = "ISNULL(fk0.DisplayName,'[Company not Specified]')"
                    strJoinON &= " Left Join AssoHeader fk0 on fk0.pRowID = POHdr.CompanyID And fk0.AssociateTypeID = '91'"

                Case Else           ' Customer
                    strXValue = "ISNULL(fk0.DisplayName,'[Customer not Specified]')"
                    strJoinON &= " Left Join AssoHeader fk0 on fk0.pRowID = POHdr.CustomerID "
                    If ForDnReceipt Then
                        strXValWhere &= " And Convert(int,RcptHdr.AssociateTypeID) = 1 "
                    End If
            End Select
        End Sub

        Private Sub BuildWhere_PO(ByRef strQry As String, ByRef dtSelCri As DataTable)
            Dim strFilterCondition, strValue1, strValue As String
            strValue1 = "" : strValue = ""

            ' -- User Type Filter ---------------------------------------
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " And POHdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And POHdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And POHdr.MerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            Else
                strQry &= "   And ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' " & _
                    "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') >= 0 "
            End If
            ' -----------------------------------------------------------

            ' -- Customer -----------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 4, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                strQry &= " And POHdr.CustomerID = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- Season -------------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 5, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                strQry &= " And POHdr.SeasonID = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- Vendor -------------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 11, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                strQry &= " And POHdr.VendorID = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- Company ------------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 12, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                strQry &= " And POHdr.CompanyID = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- Team ---------------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 21, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                strQry &= " And POHdr.TeamID = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- MR -----------------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 22, strValue1, , , strValue)
            If Trim(strFilterCondition) <> "" Then
                strQry &= " And POHdr.MRTeam = '" & Trim(strFilterCondition) & "' "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " & Trim(strValue1)
            End If
            ' -----------------------------------------------------------

            ' -- Order Status ----------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 31, , , , strValue)
            If strFilterCondition <> "" Then
                Select Case Val(strFilterCondition)
                    Case 0                  ' 0 - Open
                        strQry &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "
                        strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": Open"
                    Case 20                 ' 20 - Hold
                        strQry &= " And ( (Convert(int,POHdr.Status) = 20 And ISNULL(POItemHdr.Status,0) in (0,20) ) Or (Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
                        strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": On Hold"
                    Case 50                  ' 50 - Cancelled
                        strQry &= " And ((Convert(int,POHdr.Status) = 50 And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "
                        strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": Cancelled"
                    Case 65                  ' 65 - Closed
                        strQry &= " And ( (Convert(int,POHdr.Status) = 65 And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "
                        strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": Closed"
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Order Status ----------------------------------

            ' -- Order Type ------------------------------------------
            strFilterCondition = FrontObject.GetFormConfigObjectDetail(dtSelCri, 32, , , , strValue)
            If Val(strFilterCondition) > 0 Then
                strQry &= " and POHdr.OrderType = " & (Val(strFilterCondition) - 1) & " "
                strSelectionString &= IIf(Trim(strSelectionString) = "", "", "; ") & Trim(strValue) & ": " _
                    & IIf(Val(strFilterCondition) = 3, "Promotional", IIf(Val(strFilterCondition) = 3, "Repeat", "Initial"))
            End If
            ' -- End - Order Type ------------------------------------

        End Sub

        Private Sub showMsg()
            Response.Write("<span style='color:#666; font-family:verdana; font-size:12px;'>No Record. Please Configure Selection Criteria</span>")
            Response.End()
        End Sub
#End Region

#Region " Client Side Code "
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            'Registering Script with Script Manager'

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub
#End Region

    End Class
End Namespace