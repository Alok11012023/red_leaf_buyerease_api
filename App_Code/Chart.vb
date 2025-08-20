Option Infer On
Imports System.Web
Imports System.Web.UI.DataVisualization.Charting
Imports System.Linq
Public Class MISChart
    Public ChartControl As Chart
    Dim MSChart As New Chart()
    Dim s As New Series()
    Dim s1 As New Series()
    Dim s2 As New Series()
    Dim area As New ChartArea()
    Dim lCol As New Legend()
    Dim CommonFxn As CommonLayer.Common
    Dim arrParamString(), GroupName, strValue As String
    Dim Width As Integer = 400, DateFormat = 1
    Dim intTopN As Int16 = 0
    Public ChartHeading As String

    Public Sub New(ByVal RepID As String, ByVal dt As DataTable, ByVal arrParamString() As String, Optional ByVal intTopN As Int16 = 0, Optional ByVal Height As Integer = 550, Optional ByVal ChartHeading As String = "")
        CommonFxn = HttpContext.Current.Session("CommonFxn")
        Me.arrParamString = arrParamString
        Me.intTopN = intTopN
        MSChart.Width = 800
        MSChart.Height = Height
        Me.ChartHeading = ChartHeading
        GenerateChart(RepID, dt)

        MSChart.DataSource = dt
        MSChart.DataBind()
        ChartControl = MSChart
    End Sub

    Private Sub GenerateChart(ByVal RepID As String, ByRef dt As DataTable)

        ' ----- If no data ---------------------------------------
        If dt Is Nothing Or dt.Rows.Count <= 0 Then Exit Sub
        ' --------------------------------------------------------

        Select Case RepID

            Case "MIS084A"              ' Business Revenue Growth Comparison

                GenerateBusinessRevenue(dt)

            Case "MIS084B"              ' On-Time Deliveries Comparison

                GenerateOnTimeDelivery(dt)

            Case "MIS084C"              ' Claims Comparison

                GenerateClaimComparison(dt)

            Case "MIS084D"              ' Inspection Summaries

                GenerateInspectionSummary(dt)

            Case "MISQVSPO"             ' Quatation VS Customer PO Count

                Generate_Quot_VS_PO(dt)

            Case "MIS024C"              ' Commission Fund Flow - Periodic Comparison

                'GenerateCommissionPeriodicComparison(dt)
                GeneratePeriodicComparison(dt, "Commission Periodic Comparision")

            Case "MIS025C"              ' Commission Fund Flow - Periodic Projection

                GeneratePeriodicComparison(dt, "Commission Periodic Projection")

            Case "MIS026C"              ' Commission Receipt Periodic comparison

                GeneratePeriodicComparison(dt, "Commission Receipt Periodic Comparison")

            Case "MIS088"         ' PO Periodic
                If Val(arrParamString(25)) < 1 Then Exit Sub ' Consolidated
                GeneratePeriodicComparison(dt, "Customer PO Periodic Comparision")

            Case "MIS089"         ' PO Periodic
                GenerateCustomerPOGrowthComparison(dt)

            Case Else

        End Select
    End Sub

#Region " Generate Report Functions "

#Region " Business Snapshot "
    Private Sub GenerateBusinessRevenue(ByVal dt As DataTable)

        MSChart.BorderSkin.SkinStyle = BorderSkinStyle.Emboss
        MSChart.Palette = ChartColorPalette.BrightPastel
        MSChart.BorderlineDashStyle = ChartDashStyle.Solid
        MSChart.BackGradientStyle = GradientStyle.TopBottom
        MSChart.BackColor = System.Drawing.Color.FromArgb(211, 223, 240)
        MSChart.IsSoftShadows = False
        MSChart.Titles.Add("Business Revenue")
        MSChart.Titles(0).Font = New Drawing.Font(MSChart.Titles(0).Font, Drawing.FontStyle.Bold)
        ' ---------------------------------------------------------
        ' ----------------- Add Legend ----------------------------
        lCol.BackColor = System.Drawing.Color.Transparent
        lCol.IsTextAutoFit = True
        lCol.IsEquallySpacedItems = True
        MSChart.Legends.Add(lCol)
        ' ---------------------------------------------------------
        'MSChart.DataSource = dt
        ' ------------------ Add Series ---------------------------
        s = New Series()
        MSChart.Series.Add(s)
        MSChart.Series(0).ChartType = SeriesChartType.Column
        MSChart.Series(0).Label = "#PERCENT"
        MSChart.Series(0).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(0).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(0).BorderColor = Drawing.Color.Gray

        MSChart.Series(0)("PieLabelStyle") = "Outside"
        MSChart.Series(0)("PieDrawingStyle") = "Concave"
        MSChart.Series(0)("CollectedThreshold") = 5
        MSChart.Series(0)("CollectedLegendText") = "Others"
        MSChart.Series(0)("CollectedSliceExploded") = True
        MSChart.Series(0)("CollectedColor") = "Green"
        MSChart.Series(0).ToolTip = "Shipped Value : #VAL"
        MSChart.Series(0)("PixelPointWidth") = "40"

        s1 = New Series()
        MSChart.Series.Add(s1)
        MSChart.Series(1).ChartType = SeriesChartType.Column
        MSChart.Series(1).Label = "#PERCENT"
        MSChart.Series(1).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(1).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(1).BorderColor = Drawing.Color.Gray

        MSChart.Series(1)("PieLabelStyle") = "Outside"
        MSChart.Series(1)("PieDrawingStyle") = "Concave"
        MSChart.Series(1)("CollectedThreshold") = 5
        MSChart.Series(1)("CollectedLegendText") = "Others"
        MSChart.Series(1)("CollectedSliceExploded") = True
        MSChart.Series(1)("CollectedColor") = "Green"
        MSChart.Series(1).ToolTip = "Shipped Value : #VAL"
        MSChart.Series(1)("PixelPointWidth") = "40"
        ' ---------------------------------------------------------
        'MSChart.Series.Clear()
        ' ------------------- Add Chart Area ----------------------
        MSChart.ChartAreas.Add(area)
        MSChart.ChartAreas(0).BackSecondaryColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).ShadowColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackGradientStyle = GradientStyle.TopBottom
        MSChart.ChartAreas(0).AxisY.Title = "Shipped Value (In Rs. ) "
        MSChart.ChartAreas(0).AxisY.LabelStyle.Format = "{#}"
        MSChart.ChartAreas(0).AxisX.LabelStyle.Angle = -45
        MSChart.ChartAreas(0).AxisY.Minimum = 0
        MSChart.ChartAreas(0).AxisX.Interval = 1
        ' ---------------------------------------------------------  
        ' MSChart.DataSource = dt
        With MSChart.Series(0)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() '"GroupName3"
            .YValueMembers = dt.Columns("ShipYTDValueLY").ToString() ' "ShipYTDValueLY"
        End With

        ' MSChart.DataSource = dt
        With MSChart.Series(1)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() ' "GroupName3"
            .YValueMembers = dt.Columns("ShipYTDValueCY").ToString() ' "ShipYTDValueCY"
        End With

        MSChart.Series(0).LegendText = "Shipped Value (ShipYTDValueLY)"
        MSChart.Series(1).LegendText = "Shipped Value (ShipYTDValueCY)"

        MSChart.Legends.Add("Legend")
        MSChart.Legends(0).Docking = Docking.Bottom
        MSChart.Legends(0).Alignment = Drawing.StringAlignment.Center
        MSChart.Legends(0).Title = "ITEMS"

    End Sub

    Private Sub GenerateOnTimeDelivery(ByVal dt As DataTable)
        MSChart.Width = 800
        MSChart.Height = 550
        MSChart.BorderSkin.SkinStyle = BorderSkinStyle.Emboss
        MSChart.Palette = ChartColorPalette.BrightPastel
        MSChart.BorderlineDashStyle = ChartDashStyle.Solid
        MSChart.BackGradientStyle = GradientStyle.TopBottom
        MSChart.BackColor = System.Drawing.Color.FromArgb(211, 223, 240)
        MSChart.IsSoftShadows = False
        MSChart.Titles.Add("On Time Deliveries")
        MSChart.Titles(0).Font = New Drawing.Font(MSChart.Titles(0).Font, Drawing.FontStyle.Bold)
        ' ---------------------------------------------------------
        ' ----------------- Add Legend ----------------------------
        lCol.BackColor = System.Drawing.Color.Transparent
        lCol.IsTextAutoFit = True
        lCol.IsEquallySpacedItems = True
        MSChart.Legends.Add(lCol)
        ' ---------------------------------------------------------
        'MSChart.DataSource = dt
        ' ------------------ Add Series ---------------------------
        s = New Series()
        MSChart.Series.Add(s)
        MSChart.Series(0).ChartType = SeriesChartType.Column
        MSChart.Series(0).Label = "#PERCENT"
        MSChart.Series(0).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(0).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(0).BorderColor = Drawing.Color.Gray

        MSChart.Series(0)("PieLabelStyle") = "Outside"
        MSChart.Series(0)("PieDrawingStyle") = "Concave"
        MSChart.Series(0)("CollectedThreshold") = 5
        MSChart.Series(0)("CollectedLegendText") = "Others"
        MSChart.Series(0)("CollectedSliceExploded") = True
        MSChart.Series(0)("CollectedColor") = "Green"
        MSChart.Series(0).ToolTip = "Shipped Value : #VAL"
        MSChart.Series(0)("PixelPointWidth") = "40"

        s1 = New Series()
        MSChart.Series.Add(s1)
        MSChart.Series(1).ChartType = SeriesChartType.Column
        MSChart.Series(1).Label = "#PERCENT"
        MSChart.Series(1).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(1).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(1).BorderColor = Drawing.Color.Gray

        MSChart.Series(1)("PieLabelStyle") = "Outside"
        MSChart.Series(1)("PieDrawingStyle") = "Concave"
        MSChart.Series(1)("CollectedThreshold") = 5
        MSChart.Series(1)("CollectedLegendText") = "Others"
        MSChart.Series(1)("CollectedSliceExploded") = True
        MSChart.Series(1)("CollectedColor") = "Green"
        MSChart.Series(1).ToolTip = "Shipped Value : #VAL"
        MSChart.Series(1)("PixelPointWidth") = "40"
        ' ---------------------------------------------------------
        'MSChart.Series.Clear()
        ' ------------------- Add Chart Area ----------------------
        MSChart.ChartAreas.Add(area)
        MSChart.ChartAreas(0).BackSecondaryColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).ShadowColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackGradientStyle = GradientStyle.TopBottom
        MSChart.ChartAreas(0).AxisY.Title = "Shipped Value (In Rs. ) "
        MSChart.ChartAreas(0).AxisY.LabelStyle.Format = "{#}"
        MSChart.ChartAreas(0).AxisX.LabelStyle.Angle = -45
        MSChart.ChartAreas(0).AxisY.Minimum = 0
        MSChart.ChartAreas(0).AxisX.Interval = 1
        ' ---------------------------------------------------------  
        ' MSChart.DataSource = dt
        With MSChart.Series(0)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() '"GroupName3"
            .YValueMembers = dt.Columns("ShipYTDValueLY").ToString() ' "ShipYTDValueLY"
        End With

        ' MSChart.DataSource = dt
        With MSChart.Series(1)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() ' "GroupName3"
            .YValueMembers = dt.Columns("ShipYTDValueCY").ToString() ' "ShipYTDValueCY"
        End With

        MSChart.Series(0).LegendText = "Shipped Value (ShipYTDValueLY)"
        MSChart.Series(1).LegendText = "Shipped Value (ShipYTDValueCY)"

        MSChart.Legends.Add("Legend")
        MSChart.Legends(0).Docking = Docking.Bottom
        MSChart.Legends(0).Alignment = Drawing.StringAlignment.Center
        MSChart.Legends(0).Title = "ITEMS"

    End Sub

    Private Sub GenerateClaimComparison(ByVal dt As DataTable)

        MSChart.BorderSkin.SkinStyle = BorderSkinStyle.Emboss
        MSChart.Palette = ChartColorPalette.BrightPastel
        MSChart.BorderlineDashStyle = ChartDashStyle.Solid
        MSChart.BackGradientStyle = GradientStyle.TopBottom
        MSChart.BackColor = System.Drawing.Color.FromArgb(211, 223, 240)
        MSChart.IsSoftShadows = False
        MSChart.Titles.Add("Claim Comparison")
        MSChart.Titles(0).Font = New Drawing.Font(MSChart.Titles(0).Font, Drawing.FontStyle.Bold)
        ' ---------------------------------------------------------
        ' ----------------- Add Legend ----------------------------
        lCol.BackColor = System.Drawing.Color.Transparent
        lCol.IsTextAutoFit = True
        lCol.IsEquallySpacedItems = True
        MSChart.Legends.Add(lCol)
        ' ---------------------------------------------------------
        'MSChart.DataSource = dt
        ' ------------------ Add Series ---------------------------
        s = New Series()
        MSChart.Series.Add(s)
        MSChart.Series(0).ChartType = SeriesChartType.Column
        MSChart.Series(0).Label = "#PERCENT"
        MSChart.Series(0).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(0).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(0).BorderColor = Drawing.Color.Gray

        MSChart.Series(0)("PieLabelStyle") = "Outside"
        MSChart.Series(0)("PieDrawingStyle") = "Concave"
        MSChart.Series(0)("CollectedThreshold") = 5
        MSChart.Series(0)("CollectedLegendText") = "Others"
        MSChart.Series(0)("CollectedSliceExploded") = True
        MSChart.Series(0)("CollectedColor") = "Green"
        MSChart.Series(0).ToolTip = "Shipped Value : #VAL"
        MSChart.Series(0)("PixelPointWidth") = "40"

        s1 = New Series()
        MSChart.Series.Add(s1)
        MSChart.Series(1).ChartType = SeriesChartType.Column
        MSChart.Series(1).Label = "#PERCENT"
        MSChart.Series(1).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(1).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(1).BorderColor = Drawing.Color.Gray

        MSChart.Series(1)("PieLabelStyle") = "Outside"
        MSChart.Series(1)("PieDrawingStyle") = "Concave"
        MSChart.Series(1)("CollectedThreshold") = 5
        MSChart.Series(1)("CollectedLegendText") = "Others"
        MSChart.Series(1)("CollectedSliceExploded") = True
        MSChart.Series(1)("CollectedColor") = "Green"
        MSChart.Series(1).ToolTip = "Shipped Value : #VAL"
        MSChart.Series(1)("PixelPointWidth") = "40"
        ' ---------------------------------------------------------
        'MSChart.Series.Clear()
        ' ------------------- Add Chart Area ----------------------
        MSChart.ChartAreas.Add(area)
        MSChart.ChartAreas(0).BackSecondaryColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).ShadowColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackGradientStyle = GradientStyle.TopBottom
        MSChart.ChartAreas(0).AxisY.Title = "Shipped Value (In Rs. ) "
        MSChart.ChartAreas(0).AxisY.LabelStyle.Format = "{#}"
        MSChart.ChartAreas(0).AxisX.LabelStyle.Angle = -45
        MSChart.ChartAreas(0).AxisY.Minimum = 0
        MSChart.ChartAreas(0).AxisX.Interval = 1
        ' ---------------------------------------------------------  
        ' MSChart.DataSource = dt
        With MSChart.Series(0)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() '"GroupName3"
            .YValueMembers = dt.Columns("ClaimYTDValueLY").ToString() ' "ShipYTDValueLY"
        End With

        ' MSChart.DataSource = dt
        With MSChart.Series(1)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() ' "GroupName3"
            .YValueMembers = dt.Columns("ClaimYTDValueCY").ToString() ' "ShipYTDValueCY"
        End With

        MSChart.Series(0).LegendText = "Claim Value (ClaimYTDValueLY)"
        MSChart.Series(1).LegendText = "Claim Value (ClaimYTDValueCY)"

        MSChart.Legends.Add("Legend")
        MSChart.Legends(0).Docking = Docking.Bottom
        MSChart.Legends(0).Alignment = Drawing.StringAlignment.Center
        MSChart.Legends(0).Title = "ITEMS"

    End Sub

    Private Sub GenerateInspectionSummary(ByVal dt As DataTable)

        MSChart.BorderSkin.SkinStyle = BorderSkinStyle.Emboss
        MSChart.Palette = ChartColorPalette.BrightPastel
        MSChart.BorderlineDashStyle = ChartDashStyle.Solid
        MSChart.BackGradientStyle = GradientStyle.TopBottom
        MSChart.BackColor = System.Drawing.Color.FromArgb(211, 223, 240)
        MSChart.IsSoftShadows = False
        MSChart.Titles.Add("Inspection Summary")
        MSChart.Titles(0).Font = New Drawing.Font(MSChart.Titles(0).Font, Drawing.FontStyle.Bold)
        ' ---------------------------------------------------------
        ' ----------------- Add Legend ----------------------------
        lCol.BackColor = System.Drawing.Color.Transparent
        lCol.IsTextAutoFit = True
        lCol.IsEquallySpacedItems = True
        MSChart.Legends.Add(lCol)
        ' ---------------------------------------------------------
        'MSChart.DataSource = dt
        ' ------------------ Add Series ---------------------------
        s = New Series()
        MSChart.Series.Add(s)
        MSChart.Series(0).ChartType = SeriesChartType.Column
        MSChart.Series(0).Label = "#VAL"
        MSChart.Series(0).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(0).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(0).BorderColor = Drawing.Color.Gray

        MSChart.Series(0)("PieLabelStyle") = "Outside"
        MSChart.Series(0)("PieDrawingStyle") = "Concave"
        MSChart.Series(0)("CollectedThreshold") = 5
        MSChart.Series(0)("CollectedLegendText") = "Others"
        MSChart.Series(0)("CollectedSliceExploded") = True
        MSChart.Series(0)("CollectedColor") = "Green"
        MSChart.Series(0).ToolTip = "Inspection Accepted : #VAL"
        MSChart.Series(0)("PixelPointWidth") = "40"


        s1 = New Series()
        MSChart.Series.Add(s1)
        MSChart.Series(1).ChartType = SeriesChartType.Column
        MSChart.Series(1).Label = "#VAL"
        MSChart.Series(1).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(1).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(1).BorderColor = Drawing.Color.Gray

        MSChart.Series(1)("PieLabelStyle") = "Outside"
        MSChart.Series(1)("PieDrawingStyle") = "Concave"
        MSChart.Series(1)("CollectedThreshold") = 5
        MSChart.Series(1)("CollectedLegendText") = "Others"
        MSChart.Series(1)("CollectedSliceExploded") = True
        MSChart.Series(1)("CollectedColor") = "Green"
        MSChart.Series(1).ToolTip = "Inspection Rejected : #VAL"
        MSChart.Series(1)("PixelPointWidth") = "40"

        s2 = New Series()
        MSChart.Series.Add(s2)
        MSChart.Series(2).ChartType = SeriesChartType.Column
        MSChart.Series(2).Label = "#VAL"
        MSChart.Series(2).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(2).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(2).BorderColor = Drawing.Color.Gray

        MSChart.Series(2)("PieLabelStyle") = "Outside"
        MSChart.Series(2)("PieDrawingStyle") = "Concave"
        MSChart.Series(2)("CollectedThreshold") = 5
        MSChart.Series(2)("CollectedLegendText") = "Others"
        MSChart.Series(2)("CollectedSliceExploded") = True
        MSChart.Series(2)("CollectedColor") = "Green"
        MSChart.Series(2).ToolTip = "Inspection Aborted : #VAL"
        MSChart.Series(2)("PixelPointWidth") = "40"
        ' ---------------------------------------------------------
        'MSChart.Series.Clear()
        ' ------------------- Add Chart Area ----------------------
        MSChart.ChartAreas.Add(area)
        MSChart.ChartAreas(0).BackSecondaryColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).ShadowColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackGradientStyle = GradientStyle.TopBottom
        MSChart.ChartAreas(0).AxisY.Title = "Inspection Count ( In Unit ) "
        MSChart.ChartAreas(0).AxisY.LabelStyle.Format = "{#}"
        MSChart.ChartAreas(0).AxisX.LabelStyle.Angle = -45
        MSChart.ChartAreas(0).AxisY.Minimum = 0
        MSChart.ChartAreas(0).AxisY.Interval = 1
        MSChart.ChartAreas(0).AxisX.Interval = 1
        ' ---------------------------------------------------------  
        'For Each dr As DataRow In dt.Rows
        '    If dr("InspRejected") = 0 Then
        '        dr("InspRejected") = 1
        '    End If
        '    If dr("InspAborted") = 0 Then
        '        dr("InspAborted") = 1
        '    End If
        '    If dr("InspAccepted") = 0 Then
        '        dr("InspAccepted") = 1
        '    End If
        'Next
        ' MSChart.DataSource = dt
        With MSChart.Series(0)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() '"GroupName3"
            .YValueMembers = dt.Columns("InspAccepted").ToString() ' "InspAccepted"
            '  .Color = Drawing.Color.Red
            'Dim objColTotal As Object
            'objColTotal = dt.Compute("Sum(InspAccepted)", "")
            'Dim tot As Double = Convert.ToDecimal(objColTotal)
            'If tot < 10 Then
            '    .Color = Drawing.Color.Red
            'End If
        End With

        ' MSChart.DataSource = dt
        With MSChart.Series(1)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() ' "GroupName3"
            .YValueMembers = dt.Columns("InspRejected").ToString() ' "InspRejected"
            '  .Color = Drawing.Color.Green
            'Dim objColTotal As Object
            'objColTotal = dt.Compute("Sum(InspRejected)", "")
            'Dim tot As Double = Convert.ToDecimal(objColTotal)
            'If tot < 10 Then
            '    .Color = Drawing.Color.Green
            'End If
        End With

        ' MSChart.DataSource = dt
        With MSChart.Series(2)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() ' "GroupName3"
            .YValueMembers = dt.Columns("InspAborted").ToString() ' "InspAborted"
            ' .Color = Drawing.Color.Blue
            'Dim objColTotal As Object
            'objColTotal = dt.Compute("Sum(InspAborted)", "")
            'Dim tot As Double = Convert.ToDecimal(objColTotal)
            'If tot < 10 Then
            '    .Color = Drawing.Color.Blue
            'End If
        End With

        MSChart.Series(0).LegendText = "Inspection Accepted"
        MSChart.Series(1).LegendText = "Inspection Rejected"
        MSChart.Series(2).LegendText = "Inspection Aborted"

        MSChart.Legends.Add("Legend")
        MSChart.Legends(0).Docking = Docking.Bottom
        MSChart.Legends(0).Alignment = Drawing.StringAlignment.Center
        MSChart.Legends(0).Title = "ITEMS"

    End Sub

#End Region

    Private Sub Generate_Quot_VS_PO(ByVal dt As DataTable)

        'MSChart.Width = 900
        'MSChart.Height = 550
        MSChart.Width = dt.Rows.Count * 25
        MSChart.BorderSkin.SkinStyle = BorderSkinStyle.Emboss
        MSChart.Palette = ChartColorPalette.BrightPastel
        MSChart.BorderlineDashStyle = ChartDashStyle.Solid
        MSChart.BackGradientStyle = GradientStyle.TopBottom
        MSChart.BackColor = System.Drawing.Color.FromArgb(211, 223, 240)
        MSChart.IsSoftShadows = False
        MSChart.Titles.Add("MIS Report")
        MSChart.Titles(0).Font = New Drawing.Font(MSChart.Titles(0).Font, Drawing.FontStyle.Bold)

        ' ---------------------------------------------------------
        ' ----------------- Add Legend ----------------------------
        lCol.BackColor = System.Drawing.Color.Transparent
        lCol.IsTextAutoFit = True
        lCol.IsEquallySpacedItems = True
        MSChart.Legends.Add(lCol)
        ' ---------------------------------------------------------
        'For Each dr As DataRow In dt.Rows
        '    If dr("Product Offer Count") = 0 Then
        '        dr("Product Offer Count") = 3
        '    End If
        'Next
        'MSChart.DataSource = dt
        ' ------------------ Add Series ---------------------------
        s = New Series()
        MSChart.Series.Add(s)
        MSChart.Series(0).ChartType = SeriesChartType.Column
        MSChart.Series(0).Label = "#VAL"
        MSChart.Series(0).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(0).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(0).BorderColor = Drawing.Color.Gray

        MSChart.Series(0)("PieLabelStyle") = "Outside"
        MSChart.Series(0)("PieDrawingStyle") = "Concave"
        MSChart.Series(0)("CollectedThreshold") = 5
        MSChart.Series(0)("CollectedLegendText") = "Others"
        MSChart.Series(0)("CollectedSliceExploded") = True
        MSChart.Series(0)("CollectedColor") = "Green"
        MSChart.Series(0)("PixelPointWidth") = "40"

        s1 = New Series()
        MSChart.Series.Add(s1)
        MSChart.Series(1).ChartType = SeriesChartType.Column
        MSChart.Series(1).Label = "#VAL"
        MSChart.Series(1).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(1).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(1).BorderColor = Drawing.Color.Gray

        MSChart.Series(1)("PieLabelStyle") = "Outside"
        MSChart.Series(1)("PieDrawingStyle") = "Concave"
        MSChart.Series(1)("CollectedThreshold") = 5
        MSChart.Series(1)("CollectedLegendText") = "Others"
        MSChart.Series(1)("CollectedSliceExploded") = True
        MSChart.Series(1)("CollectedColor") = "Green"
        MSChart.Series(1)("PixelPointWidth") = "40"
        ' ---------------------------------------------------------
        'MSChart.Series.Clear()
        ' ------------------- Add Chart Area ----------------------
        MSChart.ChartAreas.Add(area)
        MSChart.ChartAreas(0).BackSecondaryColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).ShadowColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackGradientStyle = GradientStyle.TopBottom
        MSChart.ChartAreas(0).AxisY.Title = "Count ( In Unit )"
        MSChart.ChartAreas(0).AxisY.LabelStyle.Format = "{#}"
        MSChart.ChartAreas(0).AxisX.LabelStyle.Angle = -45
        MSChart.ChartAreas(0).AxisY.Minimum = 0
        MSChart.ChartAreas(0).AxisY.Interval = 1
        MSChart.ChartAreas(0).AxisX.Interval = 1

        ' ---------------------------------------------------------  
        ' MSChart.DataSource = dt
        With MSChart.Series(0)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() '"GroupName3"
            .YValueMembers = dt.Columns("PO Count").ToString() ' "ShipYTDValueLY"
            .ToolTip = "  PO Count : #VAL  "
        End With

        ' MSChart.DataSource = dt
        With MSChart.Series(1)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() ' "GroupName3"
            .YValueMembers = dt.Columns("Product Offer Count").ToString() ' "ShipYTDValueCY"
            .ToolTip = "  Product Offer Count : #VAL  "
        End With

        MSChart.Series(0).LegendText = "PO Count"
        MSChart.Series(1).LegendText = "Product Offer Count"

        MSChart.Legends.Add("Legend")
        MSChart.Legends(0).Docking = Docking.Bottom
        MSChart.Legends(0).Alignment = Drawing.StringAlignment.Center
        MSChart.Legends(0).Title = "ITEMS"

    End Sub

    Private Sub GenerateCommissionPeriodicComparison(ByVal dt As DataTable)

        Dim AmountType As String = ""

        MSChart.Width = 900
        'MSChart.Height = 550
        MSChart.BorderSkin.SkinStyle = BorderSkinStyle.Emboss
        MSChart.Palette = ChartColorPalette.BrightPastel
        MSChart.BorderlineDashStyle = ChartDashStyle.Solid
        MSChart.BackGradientStyle = GradientStyle.TopBottom
        MSChart.BackColor = System.Drawing.Color.FromArgb(211, 223, 240)
        MSChart.IsSoftShadows = False
        MSChart.Titles.Add("MIS (commission periodic Comparison)")
        MSChart.Titles(0).Font = New Drawing.Font(MSChart.Titles(0).Font, Drawing.FontStyle.Bold)

        ' ---------------------------------------------------------
        ' ----------------- Add Legend ----------------------------
        lCol.BackColor = System.Drawing.Color.Transparent
        lCol.IsTextAutoFit = True
        lCol.IsEquallySpacedItems = True
        MSChart.Legends.Add(lCol)
        ' ---------------------------------------------------------
        'For Each dr As DataRow In dt.Rows
        '    If dr("YValue1") = 0 Then
        '        dr("YValue1") = 30
        '    End If
        '    If dr("TaxAmount") = 0 Then
        '        dr("TaxAmount") = 40
        '    End If
        'Next
        'MSChart.DataSource = dt
        ' ------------------ Add Series ---------------------------
        s = New Series()
        MSChart.Series.Add(s)
        MSChart.Series(0).ChartType = SeriesChartType.Column
        MSChart.Series(0).Label = "#VAL"
        MSChart.Series(0).LabelBorderColor = Drawing.Color.Silver
        MSChart.Series(0).LabelBackColor = Drawing.Color.LightYellow
        MSChart.Series(0).BorderColor = Drawing.Color.Gray

        MSChart.Series(0)("PieLabelStyle") = "Outside"
        MSChart.Series(0)("PieDrawingStyle") = "Concave"
        MSChart.Series(0)("CollectedThreshold") = 5
        MSChart.Series(0)("CollectedLegendText") = "Others"
        MSChart.Series(0)("CollectedSliceExploded") = True
        MSChart.Series(0)("CollectedColor") = "Green"
        MSChart.Series(0)("PixelPointWidth") = "40"

        's1 = New Series()
        'MSChart.Series.Add(s1)
        'MSChart.Series(1).ChartType = SeriesChartType.Column
        'MSChart.Series(1).Label = "#VAL"
        'MSChart.Series(1).LabelBorderColor = Drawing.Color.Silver
        'MSChart.Series(1).LabelBackColor = Drawing.Color.LightYellow
        'MSChart.Series(1).BorderColor = Drawing.Color.Gray

        'MSChart.Series(1)("PieLabelStyle") = "Outside"
        'MSChart.Series(1)("PieDrawingStyle") = "Concave"
        'MSChart.Series(1)("CollectedThreshold") = 5
        'MSChart.Series(1)("CollectedLegendText") = "Others"
        'MSChart.Series(1)("CollectedSliceExploded") = True
        'MSChart.Series(1)("CollectedColor") = "Green"
        'MSChart.Series(1)("PixelPointWidth") = "40"
        ' ---------------------------------------------------------
        'MSChart.Series.Clear()
        ' ------------------- Add Chart Area ----------------------
        MSChart.ChartAreas.Add(area)
        MSChart.ChartAreas(0).BackSecondaryColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).ShadowColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackColor = System.Drawing.Color.Transparent
        MSChart.ChartAreas(0).BackGradientStyle = GradientStyle.TopBottom
        If AmountType = "0" Then
            MSChart.ChartAreas(0).AxisY.Title = "Value ( In $ )"
        Else
            MSChart.ChartAreas(0).AxisY.Title = "Value ( In Rs. )"
        End If
        MSChart.ChartAreas(0).AxisY.LabelStyle.Format = "{#}"
        MSChart.ChartAreas(0).AxisX.LabelStyle.Angle = -45
        MSChart.ChartAreas(0).AxisY.Minimum = 0
        'MSChart.ChartAreas(0).AxisY.Interval = 1
        MSChart.ChartAreas(0).AxisX.Interval = 1
        ' ---------------------------------------------------------  
        ' MSChart.DataSource = dt
        With MSChart.Series(0)
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.Int64
            .XValueMember = dt.Columns("GroupName3").ToString() '"GroupName3"
            .YValueMembers = dt.Columns("YValue1").ToString() ' "ShipYTDValueLY"
            .ToolTip = "  Amount : #VAL  "
        End With

        ' MSChart.DataSource = dt
        'With MSChart.Series(1)
        '    .ChartArea = "ChartArea1"
        '    .ChartType = SeriesChartType.Column
        '    .XValueType = ChartValueType.String
        '    .YValueType = ChartValueType.Int64
        '    .XValueMember = dt.Columns("GroupName3").ToString() ' "GroupName3"
        '    .YValueMembers = dt.Columns("TaxAmount").ToString() ' "ShipYTDValueCY"
        '    .ToolTip = "  Tax Amount : #VAL  "
        'End With

        MSChart.Series(0).LegendText = "Amount"
        'MSChart.Series(1).LegendText = "Tax Amount"

        MSChart.Legends.Add("Legend")
        MSChart.Legends(0).Docking = Docking.Bottom
        MSChart.Legends(0).Alignment = Drawing.StringAlignment.Center
        MSChart.Legends(0).Title = "ITEMS"

    End Sub

    Private Sub GenerateCustomerPOGrowthComparison(ByRef dt As DataTable)

        ' -------------------- Get Outer Most Group Name -----------------------
        GroupName = GetOuterMostGroupName(dt)

        ' Group by Data
        Dim dtFxn As New DataTableFxn(dt)
        dt = dtFxn.GroupByData(GroupName, AggregateFunction.Sum, "YValue1", "YValue2")

        ' -------------------- Set Chart Properties ----------------------------
        Width = IIf(Width > (dt.Rows.Count * 70) + 200, Width, (dt.Rows.Count * 70) + 200)

        MSChart.Width = Width
        SetDefaultChartProperties("Customer PO Growth Comparison")
        MSChart.Titles(0).Font = New Drawing.Font(MSChart.Titles(0).Font, Drawing.FontStyle.Bold)

        ' -------------------- Set Left Side Caption --------------
        If Val(arrParamString(30)) <= 5 Then ' Value wise
            If Val(arrParamString(30)) = 2 Then ' Value in Local Currency
                strValue = Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
            Else
                strValue = Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
            End If
            strValue = "Value in " & strValue
        Else
            If Val(arrParamString(30)) = 12 Then ' Item Count
                strValue = "Item Count"
            ElseIf Val(arrParamString(30)) = 11 Then ' PO Count
                strValue = "PO Count"
            Else : strValue = "Unit(s)" ' Qty
            End If
        End If

        ' -------------------- Add Chart Area ---------------------
        MSChart.ChartAreas.Add(GetNewChartArea(strValue))
        MSChart.ChartAreas(0).AxisX.LabelStyle.Angle = -45

        ' ------------------ Add Multiple Series ------------------
        MSChart.Series.Add(GetNewSeries(dt.Columns(GroupName).ToString(), "YValue1"))
        MSChart.Series.Add(GetNewSeries(dt.Columns(GroupName).ToString(), "YValue2"))


        ' ----- Set Legend Text --------------------------------------------
        strValue = CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrParamString(1), DateFormat), 0, True, False) & " to " & _
            CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrParamString(4), DateFormat), 0, True, False)
        MSChart.Series(0).LegendText = strValue ' Legend Text

        strValue = CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrParamString(2), DateFormat), 0, True, False) & " to " & _
            CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrParamString(3), DateFormat), 0, True, False)
        MSChart.Series(1).LegendText = strValue ' Legend Text

        ' -------------------- Add Legend -------------------------
        MSChart.Legends.Add(GetNewLegend("Legend", "Legends"))
    End Sub

    Private Sub GeneratePeriodicComparison(ByRef dt As DataTable, ByVal ReportTitle As String)
        Dim strValue As String
        Dim dtCol As DataTable
        Dim dtSome1, dtSome2 As DateTime

        ' -------------------- Get Outer Most Group Name -----------------------
        GroupName = GetOuterMostGroupName(dt)

        ' -------------------- Get Unique Period Values for Legends ------------
        dt.DefaultView.Sort = "YDateStart"
        dtCol = dt.DefaultView.ToTable(True, "YDateStart", "YDateEnd")

        ' -------------------- Create Pivot View of Data -----------------------
        Dim dtFxn As New DataTableFxn(dt)
        dt = dtFxn.PivotData(GroupName, "YValue1", AggregateFunction.Sum, "YDateStart")

        ' -------------------- Filter Top N Records ----------------------------
        If Me.intTopN > 0 Then
            While dt.Rows.Count > Me.intTopN
                dt.Rows.RemoveAt(dt.Rows.Count - 1)
            End While
        End If

        ' -------------------- Set Chart Properties ----------------------------
        Width = IIf(Width > (dt.Rows.Count * dt.Columns.Count * 30) + 200, Width, (dt.Rows.Count * dt.Columns.Count * 30) + 200)

        MSChart.Width = Width
        SetDefaultChartProperties(If(Me.ChartHeading <> "", Me.ChartHeading, ReportTitle))
        MSChart.Titles(0).Font = New Drawing.Font(MSChart.Titles(0).Font, Drawing.FontStyle.Bold)


        ' -------------------- Set Left Side Caption --------------
        If Val(arrParamString(30)) <= 5 Then ' Value wise
            If Val(arrParamString(30)) = 2 Then ' Value in Local Currency
                strValue = Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
            Else
                strValue = Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
            End If
            strValue = "Value in " & strValue
        Else
            If Val(arrParamString(30)) = 12 Then ' Item Count
                strValue = "Item Count"
            ElseIf Val(arrParamString(30)) = 11 Then ' PO Count
                strValue = "PO Count"
            Else : strValue = "Unit(s)" ' Qty
            End If
        End If

        ' -------------------- Add Chart Area ---------------------
        MSChart.ChartAreas.Add(GetNewChartArea(strValue))
        MSChart.ChartAreas(0).AxisX.LabelStyle.Angle = -45

        ' ------------------ Add Multiple Series ------------------
        For i = 0 To dt.Columns.Count - 2

            MSChart.Series.Add(GetNewSeries(dt.Columns(GroupName).ToString(), dt.Columns(i + 1).ToString()))
            MSChart.Series(i)("PixelPointWidth") = CStr(20 * dtCol.Rows.Count - 1)

            ' ----- Set Legend Text --------------------------------------------
            dtSome1 = CDate(dtCol.Rows(i).Item("YDateStart"))
            dtSome2 = CDate(dtCol.Rows(i).Item("YDateEnd"))
            If Val(arrParamString(25)) = 3 Then     '' Weekly
                strValue = dtSome1.ToString("d-MMM") & " to " & dtSome2.ToString("d-MMM")
            Else
                strValue = dtSome1.ToString("MMM")
                If dtSome1.Year <> dtSome2.Year Then strValue &= " " & dtSome1.ToString("yyyy") 'Yearly
                If dtSome1.Month <> dtSome2.Month Then strValue &= " to " & dtSome2.ToString("MMM") 'Monthly
                strValue &= " " & dtSome2.ToString("yyyy")
            End If
            MSChart.Series(i).LegendText = strValue ' Legend Text
        Next

        ' -------------------- Add Legend -------------------------
        MSChart.Legends.Add(GetNewLegend("Legend", "Legends"))

    End Sub

#End Region

#Region " Chart Functions "

    Private Function GetNewChartArea(ByVal AxisYTitle As String) As ChartArea
        Dim ChartArea As New ChartArea
        With ChartArea
            .BackSecondaryColor = System.Drawing.Color.Transparent
            .ShadowColor = System.Drawing.Color.Transparent
            .BackColor = System.Drawing.Color.Transparent
            .BackGradientStyle = GradientStyle.TopBottom

            .AxisY.TitleFont = New System.Drawing.Font("Arial", 10.0, System.Drawing.FontStyle.Bold)
            .AxisY.Title = AxisYTitle
            .AxisY.LabelStyle.Format = "{#}"
            .AxisY.Minimum = 0
            .AxisX.Interval = 1
        End With
        GetNewChartArea = ChartArea
    End Function

    Private Function GetNewLegend(ByVal Name As String, ByVal Title As String) As Legend
        Dim legend As New Legend(Name)
        With legend
            .BorderWidth = 1
            .BorderDashStyle = ChartDashStyle.Solid
            .BorderColor = Drawing.Color.BurlyWood
            .BackColor = System.Drawing.Color.Transparent
            .IsTextAutoFit = True
            .IsEquallySpacedItems = True
            .Docking = Docking.Bottom
            .Alignment = Drawing.StringAlignment.Center
            .Title = Title
        End With
        GetNewLegend = legend
    End Function

    Private Function GetNewSeries(ByVal XValueMember As String, ByVal YValueMembers As String, Optional ByVal ValueType As ChartValueType = ChartValueType.Double) As Series
        Dim series As New Series
        With series
            series("PieLabelStyle") = "Outside"
            series("PieDrawingStyle") = "Concave"
            series("CollectedThreshold") = 8
            series("CollectedLegendText") = "Others"
            series("CollectedSliceExploded") = True
            series("CollectedColor") = "Green"
            series("PixelPointWidth") = "40"

            .Label = "#VAL"
            .LabelFormat = "##,##,##,###"
            .LabelBorderColor = Drawing.Color.Silver
            .LabelBackColor = Drawing.Color.LightYellow
            .BorderColor = Drawing.Color.Gray
            .ChartArea = "ChartArea1"
            .ChartType = SeriesChartType.Column
            .XValueType = ChartValueType.String
            .YValueType = ChartValueType.String
            .XValueMember = XValueMember
            .YValueMembers = YValueMembers
            .ToolTip = ""
        End With
        GetNewSeries = series
    End Function

    Private Sub SetDefaultChartProperties(ByVal Title As String)
        With MSChart
            .BorderSkin.SkinStyle = BorderSkinStyle.Emboss
            .Palette = ChartColorPalette.BrightPastel
            .BorderlineDashStyle = ChartDashStyle.Solid
            .BackGradientStyle = GradientStyle.TopBottom
            .BackColor = System.Drawing.Color.FromArgb(211, 223, 240)
            .IsSoftShadows = False
            .Titles.Add(Title)
        End With
    End Sub
#End Region

#Region " Support Functions "
    Public Function GetImageTag() As String
        Dim ImagePath, ImageFileName As String

        If ChartControl Is Nothing Then Return ""

        ImageFileName = "TempChart_" & Format(Now, "yyyyMMddhhmmssfff") & ".jpg"
        ImagePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\" & ImageFileName

        Try
            ' Save ChartControl as ImageFile
            ChartControl.SaveImage(ImagePath, ChartImageFormat.Jpeg)
        Catch ex As Exception
            Return ""
        End Try

        ImagePath = HttpContext.Current.Request.Url.GetLeftPart(UriPartial.Authority) + VirtualPathUtility.ToAbsolute("~/" + "Temp/" & ImageFileName)
        Return String.Format("<table><tr><td><img src='{0}' /></td></tr></table>", ImagePath)
    End Function

    Private Function GetOuterMostGroupName(ByVal dt As DataTable) As String
        If dt.Select("GroupName1 <> ''").Length > 0 Then
            GetOuterMostGroupName = "GroupName1"
        ElseIf dt.Select("GroupName2 <> ''").Length > 0 Then
            GetOuterMostGroupName = "GroupName2"
        Else : GetOuterMostGroupName = "GroupName3"
        End If
    End Function

    Private Function GroupByDataTable(ByVal dt As DataTable, ByVal GroupByField As String, ByVal SumField As String) As DataTable
        Dim dtTemp As New DataTable
        dtTemp.Columns.Add(GroupName, GetType(String))
        dtTemp.Columns.Add("YValue1")
        dtTemp.Columns.Add("YValue2")
        Dim query As IEnumerable = From row In dt.AsEnumerable() _
                    Group row By GroupName = row.Field(Of String)(GroupByField) Into grp = Group _
                    Select New With {Key GroupName, _
                                     .YValue1 = grp.Sum(Function(r) r.Field(Of Object)(SumField)), _
                                     .YValue2 = grp.Sum(Function(r) r.Field(Of Object)("YValue2"))}
        Dim dr As DataRow
        For Each row In query
            dr = dtTemp.NewRow()
            dr(GroupName) = row.GroupName
            dr("YValue1") = row.YValue1
            dr("YValue2") = row.YValue2
            dtTemp.Rows.Add(dr)
        Next
        GroupByDataTable = dtTemp
    End Function

#End Region
End Class