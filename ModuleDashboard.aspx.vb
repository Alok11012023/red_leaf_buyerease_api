Imports ReportControl = BuyerEaseBH.UserControl_ReportUserControl
Imports System.Collections.Generic

Namespace BuyerEaseBH
    Partial Class ModuleDashboard
        Inherits BuyerEaseBH.SecurePage

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public ds As DataSet
        Public dtFormConfig As DataTable
        Public drPreCS() As DataRow
        Public strUserParam, strQry, strFormID, sModuleName, url, cmpID As String
        Dim intDtFormat As Integer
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
            Ajax.Utility.RegisterTypeForAjax(GetType(ModuleDashboard))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Me.Title = "Welcome to " & Trim(CommonFxn.SystemValues.Item("ProductName")) & ""
            url = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)
            ' CommonFxn.User.ProcessUserOptions()
            strFormID = "BUYEREASEDASHBOARD"
            Dim _AdditionalParameters As New Dictionary(Of String, ArrayList)
            Dim alist As New ArrayList
            alist.Add("test,test")
            _AdditionalParameters.Add("test", alist)
            '' hlpTest.AdditionalParameters = _AdditionalParameters
            strUserParam = Trim(Request("param"))
            cmpID = Session("cmmName")
            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
                Exit Sub
            End If

            If CommonFxn.User.LoggedIn Then
                'FrontObject.MakeC1Menu(C1MainMenu, strUserParam)
            End If




            Dim ds1 As DataSet
            ds1 = CommonFxn.GetData("Select  * from SysNav0 where ModuleID='" & Request("ModuleID") & "'")

            sModuleName = ds1.Tables(0).Rows(0)("ModuleName").ToString().Replace("_", " ").Replace("\n", " ")
            'lblCaption.Text = ds1.Tables(0).Rows(0)("ModuleName").ToString().Replace("_", " ").Replace("\n", " ")
            lblDescription.Text = ds1.Tables(0).Rows(0)("Description").ToString().Replace("_", " ").Replace("\n", Chr(13))
            lblDescription.Visible = (lblDescription.Text.Trim() <> "")


            '' ----- Load Module Features ------------------------------------------------------------------------
            Dim ds As DataSet
            strQry = "Select ModuleID, SubModuleID, SubModuleName, ISNULL(objType,'') as objType, ISNULL(objID,'')  as objID, " & _
                "   ISNULL(Row,0)  as Row, ISNULL(Col,0)  as Col, " & _
                "   ISNULL(RowSpan,0) as  RowSpan, ISNULL(ColSpan,0) as  ColSpan, " & _
                "   ISNULL(Row+RowSpan,0) as Rows, ISNULL(Col+ColSpan,0) As Cols, " & _
                "   ISNULL(Caption,'') as  Caption, ISNULL(Orientation,0) as  Orientation, " & _
                "   ISNULL(ReportID,'') as ReportID, ISNULL(TextColCaption,'') as TextColCaption, ISNULL(CountColCaption,'') as CountColCaption, " & _
                "   ISNULL(IDCol, '') as IDCol, ISNULL(ShowCols, '') as ShowCols, ISNULL(ColWidths,'') as ColWidths, ISNULL(ColAligns,'') as  ColAligns," & _
                "   ISNULL(Height,0) as Height, ISNULL(Width,0) as Width, ISNULL(HAlign,0) as  HAlign, ISNULL(VAlign,0) as  VAlign, " & _
                "   ISNULL(spName,'') as  spName, ISNULL(AddOnWhere,'') as  AddOnWhere, ISNULL(Link, '') as Link,ISNULL(ShowHeader,1) as ShowHeader " & _
                " From SysNav1 " & _
                " Where ModuleID='" & Request("ModuleID") & "' AND RecEnable=1 "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables.Count < 0 Or ds.Tables(0).Rows.Count < 0 Then Return
            '' ---------------------------------------------------------------------------------------------------

            tblContent.CellPadding = 0
            tblContent.CellSpacing = 0

            Dim drSub() As DataRow
            Dim intLoop As Integer
            drSub = ds.Tables(0).DefaultView.ToTable(True, "SubModuleID", "SubModuleName", "ModuleID").Select("1=1", "SubModuleID")
            For intLoop = 0 To drSub.Length - 1
                ShowSubModule(ds.Tables(0), drSub(intLoop).Item("SubModuleID"), drSub(intLoop).Item("SubModuleName"), drSub(intLoop).Item("ModuleID"))
            Next

            Return
            'Dim i, maxRow, maxCol As Integer
            'maxRow = FrontObject.ComputeDataTable(ds.Tables(0), "MAX(Rows)", "1=1")
            'maxCol = FrontObject.ComputeDataTable(ds.Tables(0), "MAX(Cols)", "1=1")

            ''For i = 0 To ds.Tables(0).Rows.Count - 1
            ''    maxRow = IIf(maxRow < ds.Tables(0).Rows(i)("Row") + ds.Tables(0).Rows(i)("RowSpan"), ds.Tables(0).Rows(i)("Row") + ds.Tables(0).Rows(i)("RowSpan"), maxRow)
            ''    maxCol = IIf(maxCol < ds.Tables(0).Rows(i)("Col") + ds.Tables(0).Rows(i)("ColSpan"), ds.Tables(0).Rows(i)("Col") + ds.Tables(0).Rows(i)("ColSpan"), maxCol)
            ''Next



            'Dim fc As New System.Web.UI.WebControls.UnitConverter()

            'For i = 1 To maxRow
            '    Dim tr As New TableRow()
            '    For j As Integer = 1 To maxCol
            '        Dim td As New TableCell()
            '        ''td.BorderStyle = BorderStyle.Solid
            '        td.Height = fc.ConvertFromString("2px")
            '        td.Width = fc.ConvertFromString("2px")
            '        tr.Cells.Add(td)
            '    Next
            '    tblContent.Rows.Add(tr)
            'Next


            'For i = 0 To ds.Tables(0).Rows.Count - 1
            '    Dim td As New TableCell()
            '    Dim tCol, tRow As Integer
            '    tCol = ds.Tables(0).Rows(i)("Col") - 1
            '    tRow = ds.Tables(0).Rows(i)("Row") - 1
            '    td = tblContent.Rows(tRow).Cells(tCol)

            '    If ds.Tables(0).Rows(i)("ObjType") = "UCR" Then
            '        Dim RepUserControl As UserControl_ReportUserControl = CType(Page.LoadControl("~/UserControl/ReportUserControl.ascx"), UserControl_ReportUserControl)
            '        RepUserControl.ControlCaption = ds.Tables(0).Rows(i)("Caption")
            '        RepUserControl.ReportID = "Location"


            '        RepUserControl.TextColCaption = ds.Tables(0).Rows(i)("ShowCols")
            '        RepUserControl.ColWidths = ds.Tables(0).Rows(i)("ColWidths")
            '        RepUserControl.ColAligns = ds.Tables(0).Rows(i)("ColAligns")
            '        RepUserControl.SpName = ds.Tables(0).Rows(i)("spName")
            '        RepUserControl.Addonwhere = ds.Tables(0).Rows(i)("Addonwhere").ToString()




            '        RepUserControl.Link = ds.Tables(0).Rows(i)("link")
            '        RepUserControl.Height = ds.Tables(0).Rows(i)("Height")
            '        RepUserControl.Width = ds.Tables(0).Rows(i)("Width")
            '        RepUserControl.ShowHeader = ds.Tables(0).Rows(i)("ShowHeader")

            '        td.Controls.Add(RepUserControl)

            '    End If
            '    If ds.Tables(0).Rows(i)("ObjType") = "UCL" Then

            '        Dim RepUserControl As UserControl_LinkUserControl = CType(Page.LoadControl("~/UserControl/LinkUserControl.ascx"), UserControl_LinkUserControl)
            '        RepUserControl.ControlCaption = ds.Tables(0).Rows(i)("Caption")
            '        RepUserControl.ReportID = ds.Tables(0).Rows(i)("ObjID")
            '        RepUserControl.ModuleID = ds.Tables(0).Rows(i)("ModuleID")
            '        RepUserControl.Height = ds.Tables(0).Rows(i)("Height")
            '        RepUserControl.Width = ds.Tables(0).Rows(i)("Width")


            '        td.Controls.Add(RepUserControl)

            '    End If

            '    td.HorizontalAlign = IIf(ds.Tables(0).Rows(i)("HAlign") = 0, HorizontalAlign.Left, IIf(ds.Tables(0).Rows(i)("HAlign") = 2, HorizontalAlign.Right, HorizontalAlign.Center))
            '    td.VerticalAlign = IIf(ds.Tables(0).Rows(i)("VAlign") = 0, VerticalAlign.Top, IIf(ds.Tables(0).Rows(i)("VAlign") = 2, VerticalAlign.Bottom, VerticalAlign.Middle))

            '    td.ColumnSpan = ds.Tables(0).Rows(i)("ColSpan")
            '    td.RowSpan = ds.Tables(0).Rows(i)("RowSpan")
            '    If td.ColumnSpan > 0 Then
            '        For cl As Integer = tCol + (td.ColumnSpan - 1) To tCol + 1 Step -1
            '            tblContent.Rows(tRow).Cells.RemoveAt(cl)
            '        Next
            '    End If
            '    If td.RowSpan > 0 Then
            '        For cl As Integer = tRow + (td.RowSpan - 1) To tRow + 1 Step -1
            '            tblContent.Rows(cl).Cells.RemoveAt(tCol)
            '        Next
            '    End If

            'Next
        End Sub
        Private Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.PreRender
            dtFormConfig = FrontObject.GetFormConfig(strFormID)
            BuildClientSideScript()
        End Sub
        Private Sub ancLogout_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ancLogout.ServerClick
            FrontObject.LogmeOUT(True)
        End Sub

        Private Sub ShowSubModule(ByVal dt As DataTable, ByVal strSubModuleID As String, ByVal strSubModuleName As String, Optional ByVal ModuleID As String = "")

            Dim i, j, maxRow, maxCol As Integer
            Dim tbl As Table
            Dim tr As TableRow
            Dim td As TableCell
            Dim fc As New System.Web.UI.WebControls.UnitConverter()


            '' ----- Add Gap -------------------------------------------------------------------------------------
            tr = New TableRow()
            td = New TableCell()
            td.ColumnSpan = 2
            td.Text = "&nbsp;"
            td.CssClass = "ElevenPX"
            tr.Cells.Add(td)
            tblContent.Rows.Add(tr)
            '' ---------------------------------------------------------------------------------------------------



            '' NEW CHENGES

            If ModuleID = "515" Then
                Dim tCol, tRow As Integer
                Dim dr() As DataRow

                If strSubModuleName = "Masters" Or strSubModuleName = "Reports on which further work can be Done" Then
                    'var(hrControl = New HtmlGenericControl("hr"))
                    'this.Page.Form.FindControl("ContentPlaceHolder1").Controls.Add(hrControl)

                    If strSubModuleName.Trim() <> "" Then
                        tr = New TableRow()
                        tr.Style.Add("height", "24px")
                        tr.Style.Add("text-align", "center")
                        td = New TableCell()
                        td.Text = strSubModuleName
                        td.CssClass = "SubDBHeading ShadowBorder"
                        If strSubModuleName = "Reports on which further work can be Done" Then

                            td.CssClass = "Hr1 SubDBHeading ShadowBorder"
                        End If

                        'td.ForeColor = Drawing.Color.DarkGreen
                        'td.HorizontalAlign = HorizontalAlign.Left
                        'td.VerticalAlign = VerticalAlign.Bottom
                        'td.BorderStyle = BorderStyle.Solid
                        'td.BorderColor = Drawing.Color.DeepSkyBlue
                        'td.BorderWidth = 1
                        tr.Cells.Add(td)
                        tblContent.Rows.Add(tr)
                    End If
                    '' ---------------------------------------------------------------------------------------------------

                    '' ===== Add Child Table to Show Features =====================================================================================
                    '' ----- Identify Table Size -------------------------------------------------------------------------
                    maxRow = FrontObject.ComputeDataTable(dt, "MAX(Rows)", "SubModuleID = '" & strSubModuleID & "'")
                    maxCol = FrontObject.ComputeDataTable(dt, "MAX(Cols)", "SubModuleID = '" & strSubModuleID & "'")
                    '' ---------------------------------------------------------------------------------------------------

                    '' ----- Add An Empty Table --------------------------------------------------------------------------
                    tbl = New Table()
                    tbl.Width = fc.ConvertFromString("100%")
                    tbl.CssClass = "ShadowBorder"
                    For i = 1 To maxRow
                        tr = New TableRow()
                        For j = 1 To maxCol
                            td = New TableCell()
                            tr.Cells.Add(td)
                        Next
                        tbl.Rows.Add(tr)
                    Next
                    '' ---------------------------------------------------------------------------------------------------

                    '' ----- Place Table to Big Table --------------------------------------------------------------------
                    tr = New TableRow()
                    td = New TableCell()
                    td.ColumnSpan = 2
                    td.Controls.Add(tbl)
                    td.VerticalAlign = VerticalAlign.Top
                    tr.Cells.Add(td)

                    tblContent.Rows.Add(tr)
                    '' ---------------------------------------------------------------------------------------------------
                    '' ============================================================================================================================

                    dr = dt.Select("SubModuleID = '" & strSubModuleID & "'", "Row, Col")
                    '' ----- Add Child Table to Show Features ------------------------------------------------------------
                    For i = 0 To dr.Length - 1
                        tCol = dr(i)("Col") - 1
                        tRow = dr(i)("Row") - 1
                        td = tbl.Rows(tRow).Cells(tCol)
                        td.Text = ""
                        td.Style.Add("padding-left", "12px")
                        If dr(i)("ObjType") = "UCR" Then
                            'Dim RepUserControl As UserControl_ReportUserControl = CType(Page.LoadControl("~/UserControl/ReportUserControl.ascx"), UserControl_ReportUserControl)
                            Dim RepUserControl As UserControl_ReportUserControlNew = CType(Page.LoadControl("~/UserControl/ReportUserControlNew.ascx"), BuyerEaseBH.UserControl_ReportUserControlNew)
                            RepUserControl.ControlCaption = dr(i)("Caption")
                            RepUserControl.ReportID = "Location"

                            RepUserControl.TextColCaption = dr(i)("ShowCols")
                            RepUserControl.ColWidths = dr(i)("ColWidths")
                            RepUserControl.ColAligns = dr(i)("ColAligns")
                            RepUserControl.SpName = dr(i)("spName")
                            RepUserControl.Addonwhere = BuildAddOnWhere(dr(i)("Addonwhere"))
                            RepUserControl.TextColCaption = dr(i)("TextColCaption")
                            RepUserControl.CountColCaption = dr(i)("CountColCaption")
                            RepUserControl.IdColumn = dr(i)("IdCol")
                            RepUserControl.Link = dr(i)("link")
                            RepUserControl.Height = dr(i)("Height")
                            RepUserControl.Width = dr(i)("Width")
                            RepUserControl.ShowHeader = dr(i)("ShowHeader")
                            RepUserControl.ShowCols = dr(i)("ShowCols")

                            td.Controls.Add(RepUserControl)



                        ElseIf dr(i)("ObjType") = "UCRH" Then

                            'Dim RepUserControl As BuyerEaseBH.UserControl_HTMLReport = CType(Page.LoadControl("~/UserControl/HTMLReport.ascx"), BuyerEaseBH.UserControl_HTMLReport)
                            Dim RepUserControl As UserControl_HTMLReportNew = CType(Page.LoadControl("~/UserControl/HTMLReportNew.ascx"), UserControl_HTMLReportNew)
                            'RepUserControl.ControlCaption = dr(i)("Caption")
                            'RepUserControl.ReportID = "Location"

                            'RepUserControl.TextColCaption = dr(i)("ShowCols")
                            'RepUserControl.ColWidths = dr(i)("ColWidths")
                            'RepUserControl.ColAligns = dr(i)("ColAligns")
                            'RepUserControl.SpName = dr(i)("spName")
                            'RepUserControl.Addonwhere = BuildAddOnWhere(dr(i)("Addonwhere"))
                            'RepUserControl.TextColCaption = dr(i)("TextColCaption")

                            'RepUserControl.Link = dr(i)("link")
                            'RepUserControl.Height = dr(i)("Height")
                            'RepUserControl.Width = dr(i)("Width")
                            RepUserControl.IDsToQuery = dr(i)("Addonwhere")
                            RepUserControl.LoadWhat = dr(i)("spName")
                            RepUserControl.Refreshable = True
                            RepUserControl.Height = dr(i)("Height")
                            RepUserControl.Width = dr(i)("Width")
                            RepUserControl.CaptionName = dr(i)("Caption")
                            td.Controls.Add(RepUserControl)

                        ElseIf dr(i)("ObjType") = "UCL" Then

                            Dim RepUserControl As UserControl_LinkUserControl = CType(Page.LoadControl("~/UserControl/LinkUserControl.ascx"), UserControl_LinkUserControl)
                            RepUserControl.ControlCaption = dr(i)("Caption")
                            RepUserControl.ReportID = dr(i)("ObjID")
                            RepUserControl.ModuleID = dr(i)("ModuleID")
                            RepUserControl.Height = dr(i)("Height")
                            RepUserControl.Width = dr(i)("Width")
                            td.Controls.Add(RepUserControl)
                            td.Style.Add("width", "1%")
                            td.Wrap = False
                        ElseIf dr(i)("ObjType") = "GRAPH" Then

                            Dim RepUserControl As UserControl_GraphViewControl = CType(Page.LoadControl("~/UserControl/GraphViewControl.ascx"), UserControl_GraphViewControl)
                            RepUserControl.Caption = dr(i)("Caption")
                            RepUserControl.ContentID = dr(i)("ObjID")
                            RepUserControl.Height = dr(i)("Height")
                            RepUserControl.Width = dr(i)("Width")
                            td.Controls.Add(RepUserControl)
                        ElseIf dr(i)("ObjType") = "RSS" Then
                            Dim lbl As New Label
                            lbl.Text = DisplayReportSubSystem(ModuleID)
                            td.Style.Add("padding", "12px")
                            td.Controls.Add(lbl)
                            'End If
                        End If

                        td.HorizontalAlign = IIf(dr(i)("HAlign") = 0, HorizontalAlign.Left, IIf(dr(i)("HAlign") = 2, HorizontalAlign.Right, HorizontalAlign.Center))
                        td.VerticalAlign = IIf(dr(i)("VAlign") = 0, VerticalAlign.Top, IIf(dr(i)("VAlign") = 2, VerticalAlign.Bottom, VerticalAlign.Middle))

                        td.ColumnSpan = dr(i)("ColSpan")
                        td.RowSpan = dr(i)("RowSpan")


                        If td.ColumnSpan > 0 Then
                            For cl As Integer = tCol + (td.ColumnSpan - 1) To tCol + 1 Step -1
                                Try
                                    tbl.Rows(tRow).Cells.RemoveAt(cl)
                                Catch ex As Exception
                                End Try
                            Next
                        End If
                        If td.RowSpan > 0 Then
                            For cl As Integer = tRow + (td.RowSpan - 1) To tRow + 1 Step -1
                                Try
                                    tbl.Rows(cl).Cells.RemoveAt(tCol)
                                Catch ex As Exception

                                End Try
                            Next
                        End If

                    Next

                ElseIf strSubModuleName = "Transactions" Or strSubModuleName = "Business Intelligence Report" Then

                    If strSubModuleName.Trim() <> "" Then
                        tr = New TableRow()
                        'tr.Style.Add("width", "300px")
                        tr.Style.Add("height", "20px")
                        tr.Style.Add("text-align", "center")

                        td = New TableCell()

                        td.Style.Add("width", "300px")
                        td.Style.Add("height", "19px")
                        td.Style.Add("text-align", "center")
                        td.Text = strSubModuleName
                        td.CssClass = "SubDBHeading ShadowBorder"
                        If strSubModuleName = "Business Intelligence Report" Then

                            td.CssClass = "Hr2 SubDBHeading ShadowBorder"



                        End If
                        tr.Cells.Add(td)
                        tblAgent.Rows.Add(tr)
                    End If
                    '' ---------------------------------------------------------------------------------------------------

                    '' ===== Add Child Table to Show Features =====================================================================================
                    '' ----- Identify Table Size -------------------------------------------------------------------------
                    maxRow = FrontObject.ComputeDataTable(dt, "MAX(Rows)", "SubModuleID = '" & strSubModuleID & "'")
                    maxCol = FrontObject.ComputeDataTable(dt, "MAX(Cols)", "SubModuleID = '" & strSubModuleID & "'")
                    '' ---------------------------------------------------------------------------------------------------

                    '' ----- Add An Empty Table --------------------------------------------------------------------------
                    tbl = New Table()
                    tbl.Width = fc.ConvertFromString("100%")
                    tbl.CssClass = "ShadowBorder"
                    For i = 1 To maxRow
                        tr = New TableRow()
                        For j = 1 To maxCol
                            td = New TableCell()
                            tr.Cells.Add(td)
                        Next
                        tbl.Rows.Add(tr)
                    Next
                    '' ---------------------------------------------------------------------------------------------------

                    '' ----- Place Table to Big Table --------------------------------------------------------------------
                    tr = New TableRow()
                    td = New TableCell()
                    td.ColumnSpan = 2
                    td.Controls.Add(tbl)
                    td.VerticalAlign = VerticalAlign.Top
                    tr.Cells.Add(td)

                    tblAgent.Rows.Add(tr)
                    '' ---------------------------------------------------------------------------------------------------
                    '' ============================================================================================================================

                    'Dim tCol, tRow As Integer
                    'Dim dr() As DataRow
                    dr = dt.Select("SubModuleID = '" & strSubModuleID & "'", "Row, Col")
                    '' ----- Add Child Table to Show Features ------------------------------------------------------------
                    For i = 0 To dr.Length - 1
                        tCol = dr(i)("Col") - 1
                        tRow = dr(i)("Row") - 1
                        td = tbl.Rows(tRow).Cells(tCol)
                        td.Text = ""
                        td.Style.Add("padding-left", "12px")
                        If dr(i)("ObjType") = "UCR" Then
                            'Dim RepUserControl As UserControl_ReportUserControl = CType(Page.LoadControl("~/UserControl/ReportUserControl.ascx"), UserControl_ReportUserControl)
                            Dim RepUserControl As UserControl_ReportUserControlNew = CType(Page.LoadControl("~/UserControl/ReportUserControlNew.ascx"), BuyerEaseBH.UserControl_ReportUserControlNew)
                            RepUserControl.ControlCaption = dr(i)("Caption")
                            RepUserControl.ReportID = "Location"

                            RepUserControl.TextColCaption = dr(i)("ShowCols")
                            RepUserControl.ColWidths = dr(i)("ColWidths")
                            RepUserControl.ColAligns = dr(i)("ColAligns")
                            RepUserControl.SpName = dr(i)("spName")
                            RepUserControl.Addonwhere = BuildAddOnWhere(dr(i)("Addonwhere"))
                            RepUserControl.TextColCaption = dr(i)("TextColCaption")
                            RepUserControl.CountColCaption = dr(i)("CountColCaption")
                            RepUserControl.IdColumn = dr(i)("IdCol")
                            RepUserControl.Link = dr(i)("link")
                            RepUserControl.Height = dr(i)("Height")
                            RepUserControl.Width = dr(i)("Width")
                            RepUserControl.ShowHeader = dr(i)("ShowHeader")
                            RepUserControl.ShowCols = dr(i)("ShowCols")

                            td.Controls.Add(RepUserControl)

                        ElseIf dr(i)("ObjType") = "UCRH" Then

                            'Dim RepUserControl As BuyerEaseBH.UserControl_HTMLReport = CType(Page.LoadControl("~/UserControl/HTMLReport.ascx"), BuyerEaseBH.UserControl_HTMLReport)
                            Dim RepUserControl As UserControl_HTMLReportNew = CType(Page.LoadControl("~/UserControl/HTMLReportNew.ascx"), UserControl_HTMLReportNew)
                            RepUserControl.IDsToQuery = dr(i)("Addonwhere")
                            RepUserControl.LoadWhat = dr(i)("spName")
                            RepUserControl.Refreshable = True
                            RepUserControl.Height = dr(i)("Height")
                            RepUserControl.Width = dr(i)("Width")
                            RepUserControl.CaptionName = dr(i)("Caption")
                            td.Controls.Add(RepUserControl)

                        ElseIf dr(i)("ObjType") = "UCL" Then

                            Dim RepUserControl As UserControl_LinkUserControl = CType(Page.LoadControl("~/UserControl/LinkUserControl.ascx"), UserControl_LinkUserControl)
                            RepUserControl.ControlCaption = dr(i)("Caption")
                            RepUserControl.ReportID = dr(i)("ObjID")
                            RepUserControl.ModuleID = dr(i)("ModuleID")
                            RepUserControl.Height = dr(i)("Height")
                            RepUserControl.Width = dr(i)("Width")
                            td.Controls.Add(RepUserControl)
                            td.Style.Add("width", "1%")
                            td.Wrap = False
                        ElseIf dr(i)("ObjType") = "GRAPH" Then

                            Dim RepUserControl As UserControl_GraphViewControl = CType(Page.LoadControl("~/UserControl/GraphViewControl.ascx"), UserControl_GraphViewControl)
                            RepUserControl.Caption = dr(i)("Caption")
                            RepUserControl.ContentID = dr(i)("ObjID")
                            RepUserControl.Height = dr(i)("Height")
                            RepUserControl.Width = dr(i)("Width")
                            td.Controls.Add(RepUserControl)
                        ElseIf dr(i)("ObjType") = "RSS" Then
                            Dim lbl As New Label
                            lbl.Text = DisplayReportSubSystem(ModuleID)
                            td.Style.Add("padding", "12px")
                            td.Controls.Add(lbl)
                            'End If
                        End If

                        td.HorizontalAlign = IIf(dr(i)("HAlign") = 0, HorizontalAlign.Left, IIf(dr(i)("HAlign") = 2, HorizontalAlign.Right, HorizontalAlign.Center))
                        td.VerticalAlign = IIf(dr(i)("VAlign") = 0, VerticalAlign.Top, IIf(dr(i)("VAlign") = 2, VerticalAlign.Bottom, VerticalAlign.Middle))

                        td.ColumnSpan = dr(i)("ColSpan")
                        td.RowSpan = dr(i)("RowSpan")


                        If td.ColumnSpan > 0 Then
                            For cl As Integer = tCol + (td.ColumnSpan - 1) To tCol + 1 Step -1
                                Try
                                    tbl.Rows(tRow).Cells.RemoveAt(cl)
                                Catch ex As Exception
                                End Try
                            Next
                        End If
                        If td.RowSpan > 0 Then
                            For cl As Integer = tRow + (td.RowSpan - 1) To tRow + 1 Step -1
                                Try
                                    tbl.Rows(cl).Cells.RemoveAt(tCol)
                                Catch ex As Exception

                                End Try
                            Next
                        End If

                    Next

                End If


                ''END ONLY ELSE CONDITION PAHALA THI




            Else
                '' ----- Show Sub Module Name ------------------------------------------------------------------------
                If strSubModuleName.Trim() <> "" Then
                    tr = New TableRow()
                    tr.Style.Add("height", "24px")
                    td = New TableCell()
                    td.Text = strSubModuleName
                    td.CssClass = "SubDBHeading ShadowBorder"
                    'td.ForeColor = Drawing.Color.DarkGreen
                    'td.HorizontalAlign = HorizontalAlign.Left
                    'td.VerticalAlign = VerticalAlign.Bottom
                    'td.BorderStyle = BorderStyle.Double
                    'td.BorderColor = Drawing.Color.DeepSkyBlue
                    'td.BorderWidth = 1
                    tr.Cells.Add(td)
                    tblContent.Rows.Add(tr)
                End If
                '' ---------------------------------------------------------------------------------------------------

                '' ===== Add Child Table to Show Features =====================================================================================
                '' ----- Identify Table Size -------------------------------------------------------------------------
                maxRow = FrontObject.ComputeDataTable(dt, "MAX(Rows)", "SubModuleID = '" & strSubModuleID & "'")
                maxCol = FrontObject.ComputeDataTable(dt, "MAX(Cols)", "SubModuleID = '" & strSubModuleID & "'")
                '' ---------------------------------------------------------------------------------------------------

                '' ----- Add An Empty Table --------------------------------------------------------------------------
                tbl = New Table()
                tbl.Width = fc.ConvertFromString("100%")
                tbl.CssClass = "ShadowBorder"
                'tbl.BorderStyle = BorderStyle.Double
                'tbl.BorderColor = Drawing.Color.LightBlue
                'tbl.BorderWidth = 1
                For i = 1 To maxRow
                    tr = New TableRow()
                    For j = 1 To maxCol
                        td = New TableCell()
                        td.Text = ""
                        tr.Cells.Add(td)
                    Next
                    tbl.Rows.Add(tr)
                Next
                '' ---------------------------------------------------------------------------------------------------

                '' ----- Place Table to Big Table --------------------------------------------------------------------
                tr = New TableRow()
                td = New TableCell()
                td.ColumnSpan = 2
                td.Controls.Add(tbl)
                td.VerticalAlign = VerticalAlign.Top
                tr.Cells.Add(td)
                tblContent.Rows.Add(tr)
                '' ---------------------------------------------------------------------------------------------------
                '' ============================================================================================================================

                Dim tCol, tRow As Integer
                Dim dr() As DataRow
                dr = dt.Select("SubModuleID = '" & strSubModuleID & "'", "Row, Col")
                '' ----- Add Child Table to Show Features ------------------------------------------------------------
                For i = 0 To dr.Length - 1
                    tCol = dr(i)("Col") - 1
                    tRow = dr(i)("Row") - 1
                    td = tbl.Rows(tRow).Cells(tCol)
                    td.Text = ""
                    td.Style.Add("padding-left", "12px")
                    If dr(i)("ObjType") = "UCR" Then
                        'Dim RepUserControl As UserControl_ReportUserControl = CType(Page.LoadControl("~/UserControl/ReportUserControl.ascx"), UserControl_ReportUserControl)
                        Dim RepUserControl As UserControl_ReportUserControlNew = CType(Page.LoadControl("~/UserControl/ReportUserControlNew.ascx"), BuyerEaseBH.UserControl_ReportUserControlNew)
                        RepUserControl.ControlCaption = dr(i)("Caption")
                        RepUserControl.ReportID = "Location"

                        RepUserControl.TextColCaption = dr(i)("ShowCols")
                        RepUserControl.ColWidths = dr(i)("ColWidths")
                        RepUserControl.ColAligns = dr(i)("ColAligns")
                        RepUserControl.SpName = dr(i)("spName")
                        RepUserControl.Addonwhere = BuildAddOnWhere(dr(i)("Addonwhere"))
                        RepUserControl.TextColCaption = dr(i)("TextColCaption")
                        RepUserControl.CountColCaption = dr(i)("CountColCaption")
                        RepUserControl.IdColumn = dr(i)("IdCol")
                        RepUserControl.Link = dr(i)("link")
                        RepUserControl.Height = dr(i)("Height")
                        RepUserControl.Width = dr(i)("Width")
                        RepUserControl.ShowHeader = dr(i)("ShowHeader")
                        RepUserControl.ShowCols = dr(i)("ShowCols")

                        td.Controls.Add(RepUserControl)




                    ElseIf dr(i)("ObjType") = "UCRH" Then

                        'Dim RepUserControl As BuyerEaseBH.UserControl_HTMLReport = CType(Page.LoadControl("~/UserControl/HTMLReport.ascx"), BuyerEaseBH.UserControl_HTMLReport)
                        Dim RepUserControl As UserControl_HTMLReportNew = CType(Page.LoadControl("~/UserControl/HTMLReportNew.ascx"), UserControl_HTMLReportNew)
                        'RepUserControl.ControlCaption = dr(i)("Caption")
                        'RepUserControl.ReportID = "Location"

                        'RepUserControl.TextColCaption = dr(i)("ShowCols")
                        'RepUserControl.ColWidths = dr(i)("ColWidths")
                        'RepUserControl.ColAligns = dr(i)("ColAligns")
                        'RepUserControl.SpName = dr(i)("spName")
                        'RepUserControl.Addonwhere = BuildAddOnWhere(dr(i)("Addonwhere"))
                        'RepUserControl.TextColCaption = dr(i)("TextColCaption")

                        'RepUserControl.Link = dr(i)("link")
                        'RepUserControl.Height = dr(i)("Height")
                        'RepUserControl.Width = dr(i)("Width")
                        RepUserControl.IDsToQuery = dr(i)("Addonwhere")
                        RepUserControl.LoadWhat = dr(i)("spName")
                        RepUserControl.Refreshable = True
                        RepUserControl.Height = dr(i)("Height")
                        RepUserControl.Width = dr(i)("Width")
                        RepUserControl.CaptionName = dr(i)("Caption")
                        td.Controls.Add(RepUserControl)

                    ElseIf dr(i)("ObjType") = "UCL" Then

                        Dim RepUserControl As UserControl_LinkUserControl = CType(Page.LoadControl("~/UserControl/LinkUserControl.ascx"), UserControl_LinkUserControl)
                        RepUserControl.ControlCaption = dr(i)("Caption")
                        RepUserControl.ReportID = dr(i)("ObjID")
                        RepUserControl.ModuleID = dr(i)("ModuleID")
                        RepUserControl.Height = dr(i)("Height")
                        RepUserControl.Width = dr(i)("Width")
                        td.Controls.Add(RepUserControl)
                        td.Style.Add("width", "1%")
                        td.Wrap = False
                    ElseIf dr(i)("ObjType") = "GRAPH" Then

                        Dim RepUserControl As UserControl_GraphViewControl = CType(Page.LoadControl("~/UserControl/GraphViewControl.ascx"), UserControl_GraphViewControl)
                        RepUserControl.Caption = dr(i)("Caption")
                        RepUserControl.ContentID = dr(i)("ObjID")
                        RepUserControl.Height = dr(i)("Height")
                        RepUserControl.Width = dr(i)("Width")
                        td.Controls.Add(RepUserControl)
                    ElseIf dr(i)("ObjType") = "RSS" Then
                        Dim lbl As New Label
                        lbl.Text = DisplayReportSubSystem(ModuleID)
                        td.Style.Add("padding", "12px")
                        td.Controls.Add(lbl)
                        'End If
                    End If

                    td.HorizontalAlign = IIf(dr(i)("HAlign") = 0, HorizontalAlign.Left, IIf(dr(i)("HAlign") = 2, HorizontalAlign.Right, HorizontalAlign.Center))
                    td.VerticalAlign = IIf(dr(i)("VAlign") = 0, VerticalAlign.Top, IIf(dr(i)("VAlign") = 2, VerticalAlign.Bottom, VerticalAlign.Middle))

                    td.ColumnSpan = dr(i)("ColSpan")
                    td.RowSpan = dr(i)("RowSpan")


                    If td.ColumnSpan > 0 Then
                        For cl As Integer = tCol + (td.ColumnSpan - 1) To tCol + 1 Step -1
                            Try
                                tbl.Rows(tRow).Cells.RemoveAt(cl)
                            Catch ex As Exception
                            End Try
                        Next
                    End If
                    If td.RowSpan > 0 Then
                        For cl As Integer = tRow + (td.RowSpan - 1) To tRow + 1 Step -1
                            Try
                                tbl.Rows(cl).Cells.RemoveAt(tCol)
                            Catch ex As Exception

                            End Try
                        Next
                    End If

                Next
            End If
            '' ---------------------------------------------------------------------------------------------------
            '' Show Report SubSytem
            'tr = New TableRow()
            ''For j = 1 To maxCol
            'td = New TableCell()
            'td.Text = ""
            'tr.Cells.Add(td)
            ''Next
            'tbl.Rows.Add(tr)

            ''If tblContent.Rows(tblContent.Rows.Count - 1).Cells.Count > tCol Then
            'td = tbl.Rows(tbl.Rows.Count - 1).Cells(0)
            'Dim lbl As New Label
            'lbl.Text = DisplayReportSubSystem(ModuleID)
            'td.Controls.Add(lbl)
            ''End If


        End Sub


        Public Sub LoadModuleData(ByVal ModuleID As String)
            Dim tbl As Table
            Dim tr As TableRow
            Dim td As TableCell
            Dim fc As New System.Web.UI.WebControls.UnitConverter()
            tr = New TableRow()
            td = New TableCell()



            Dim ds As DataSet
            strQry = "Select ModuleID, SubModuleID, SubModuleName, ISNULL(objType,'') as objType, ISNULL(objID,'')  as objID, " & _
                "   ISNULL(Row,0)  as Row, ISNULL(Col,0)  as Col, " & _
                "   ISNULL(RowSpan,0) as  RowSpan, ISNULL(ColSpan,0) as  ColSpan, " & _
                "   ISNULL(Row+RowSpan,0) as Rows, ISNULL(Col+ColSpan,0) As Cols, " & _
                "   ISNULL(Caption,'') as  Caption, ISNULL(Orientation,0) as  Orientation, " & _
                "   ISNULL(ReportID,'') as ReportID, ISNULL(TextColCaption,'') as TextColCaption, ISNULL(CountColCaption,'') as CountColCaption, " & _
                "   ISNULL(IDCol, '') as IDCol, ISNULL(ShowCols, '') as ShowCols, ISNULL(ColWidths,'') as ColWidths, ISNULL(ColAligns,'') as  ColAligns," & _
                "   ISNULL(Height,0) as Height, ISNULL(Width,0) as Width, ISNULL(HAlign,0) as  HAlign, ISNULL(VAlign,0) as  VAlign, " & _
                "   ISNULL(spName,'') as  spName, ISNULL(AddOnWhere,'') as  AddOnWhere, ISNULL(Link, '') as Link,ISNULL(ShowHeader,1) as ShowHeader " & _
                " From SysNav1 " & _
                " Where ModuleID='" & Request("ModuleID") & "' AND RecEnable=1 "
            ds = CommonFxn.GetData(strQry)

            Dim drSub() As DataRow
            Dim intLoop As Integer
            drSub = ds.Tables(0).DefaultView.ToTable(True, "SubModuleID", "SubModuleName").Select("1=1", "SubModuleID")



            For intLoop = 0 To drSub.Length - 1
                tr = New TableRow()


                Response.Write("<div class='SubDBHeading'>")
                'ds.Tables(0), drSub(intLoop).Item("SubModuleID"), drSub(intLoop).Item("SubModuleName")
                Response.Write(drSub(intLoop).Item("SubModuleName"))
                Response.Write("<table width='60%' border='0' cellpadding='0' cellspacing='0'>")
                Response.Write("<tr>")
                Response.Write("<td>")
                LoadModuleSubData(ds.Tables(0), drSub(intLoop).Item("SubModuleID"), "UCL")
                Response.Write("</td>")
                Response.Write("<td valign='Top'>")
                LoadModuleSubData(ds.Tables(0), drSub(intLoop).Item("SubModuleID"), "UCRH")
                Response.Write("<td>")
                Response.Write("<td valign='Top'>")
                LoadModuleSubData(ds.Tables(0), drSub(intLoop).Item("SubModuleID"), "UCR")
                Response.Write("<td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write("</div>")
                ' ShowSubModule(ds.Tables(0), drSub(intLoop).Item("SubModuleID"), drSub(intLoop).Item("SubModuleName"))
                'ds.Tables(0)
            Next

        End Sub
        Public Sub LoadModuleSubData(ByVal dt As DataTable, ByVal strSubModuleID As String, ByVal sObjType As String)
            Dim dr() As DataRow
            Response.Write("<ul>")
            dr = dt.Select("SubModuleID = '" & strSubModuleID & "' And ObjType='" & sObjType & "' ", "Row, Col")
            For i = 0 To dr.Length - 1
                If sObjType = "UCR" Then

                    Dim RepUserControl As UserControl_ReportUserControl = CType(Page.LoadControl("~/UserControl/ReportUserControl.ascx"), UserControl_ReportUserControl)
                    RepUserControl.ControlCaption = dr(i)("Caption")
                    RepUserControl.ReportID = "Location"
                    RepUserControl.TextColCaption = dr(i)("ShowCols")
                    RepUserControl.ColWidths = dr(i)("ColWidths")
                    RepUserControl.ColAligns = dr(i)("ColAligns")
                    RepUserControl.SpName = dr(i)("spName")
                    RepUserControl.Addonwhere = BuildAddOnWhere(dr(i)("Addonwhere"))
                    RepUserControl.TextColCaption = dr(i)("TextColCaption")
                    RepUserControl.CountColCaption = dr(i)("CountColCaption")
                    RepUserControl.IdColumn = dr(i)("IdCol")
                    RepUserControl.Link = dr(i)("link")
                    RepUserControl.Height = dr(i)("Height")
                    RepUserControl.Width = dr(i)("Width")
                    RepUserControl.ShowHeader = dr(i)("ShowHeader")
                    RepUserControl.ShowCols = dr(i)("ShowCols")
                    'td.Controls.Add(RepUserControl)
                    'Response.Write(ht)
                ElseIf sObjType = "UCRH" Then

                    Dim RepUserControl As UserControl_HTMLReport = CType(Page.LoadControl("~/UserControl/HTMLReport.ascx"), UserControl_HTMLReport)

                    RepUserControl.IDsToQuery = dr(i)("Addonwhere")
                    RepUserControl.LoadWhat = dr(i)("spName")
                    RepUserControl.Refreshable = True
                    RepUserControl.Height = dr(i)("Height")
                    RepUserControl.Width = dr(i)("Width")
                    RepUserControl.CaptionName = dr(i)("Caption")
                    'td.Controls.Add(RepUserControl)


                    Response.Write(RepUserControl)
                ElseIf sObjType = "UCL" Then

                    If dr(i).Item("Caption") = "" Then
                        LoadModuleLinkControl(dr(i).Item("ModuleID"), dr(i).Item("ObjID"), 0)
                    Else
                        Response.Write("<li>")
                        Response.Write(dr(i).Item("Caption"))
                        Response.Write("</li>")
                        LoadModuleLinkControl(dr(i).Item("ModuleID"), dr(i).Item("ObjID"), 1)
                    End If

                    'Dim RepUserControl As BuyerEaseBH.UserControl_LinkUserControl = CType(Page.LoadControl("~/UserControl/LinkUserControl.ascx"), BuyerEaseBH.UserControl_LinkUserControl)
                End If
                'Response.Write("</li>")

            Next
            Response.Write("</ul>")

        End Sub
        Public Sub LoadModuleLinkControl(ByVal ModuleID As String, ByVal ReportID As String, ByVal iulFlag As Int16)
            strQry = "Select  ISNULL(ModuleID,'') as ModuleID, ISNULL(objID,'') as objID, ISNULL(objID,'')  as objID, ISNULL(LinkID,'')  as LinkID, ISNULL(LinkName,'')  as LinkName," & _
                " ISNULL(Description,'') as  Description, ISNULL(isButton,0) as  isButton, ISNULL(URL,'') as  URL, " & _
                " ISNULL(Row,0) as  Row, ISNULL(Col,0) as Col, " & _
                " ISNULL(RowSpan,0) as RowSpan, ISNULL(ColSpan,0) as ColSpan, " & _
                " ISNULL(Row+RowSpan,0) as Rows, ISNULL(Col+ColSpan,0) as Cols, " & _
                " ISNULL(Height, 0) as Height, ISNULL(Width, 0) as Width, ISNULL(HAlign,0) as HAlign, ISNULL(VAlign,0) as  VAlign, " & _
                " ISNULL(SeqNo,0) as SeqNo , dbo.GetCommunityAccessRight(OptionID) as IsFeature, dbo.GetUserAccessRight(OptionID, '" & CommonFxn.User.ID & "') As IsRight " & _
                " From SysNav2 " & _
                " WHERE ModuleID = '" & ModuleID & "' AND ObjID = '" & ReportID & "' AND RecEnable=1 "
            ds = CommonFxn.GetData(strQry)

            If iulFlag = 1 Then
                Response.Write("<ul>")
            End If

            Dim ToolTip, sURL As String
            Dim bnlDisabled As Boolean
            If ds.Tables.Count < 0 Or ds.Tables(0).Rows.Count < 0 Then Return

            For i = 0 To ds.Tables(0).Rows.Count - 1
                ToolTip = ds.Tables(0).Rows(i)("Description")

                If ds.Tables(0).Rows(i)("IsFeature") < 1 Then
                    Continue For
                End If
                sURL = ds.Tables(0).Rows(i)("URL").ToString()

                If sURL = "" Or Val(ds.Tables(0).Rows(i)("IsRight")) < 1 Then
                    bnlDisabled = True
                    sURL = "#"
                Else
                    bnlDisabled = False
                End If

                Response.Write("<li>")
                Response.Write("<a href=" & sURL & ">")
                Response.Write(ds.Tables(0).Rows(i)("LinkName"))
                Response.Write("</a>")
                Response.Write("</li>")
            Next
            If iulFlag = 1 Then
                Response.Write("</ul>")
            End If
        End Sub

        Public Function DisplayReportSubSystem(ByVal ModuleID As String, Optional SubModuleID As String = "") As String
            Dim intLoop, iRowCount As Integer
            Dim strQry, strAnchor, strResponseString, strRepGroupID, strRepGroupName As String
            Dim blnReportGroupPrint As Boolean
            Dim ds As DataSet

            strQry = "SELECT USR.RepID, USR.pRowID, USR.pRowID As URepID, USR.OptionID, " & _
                    " USR.recDT, USR.userDtFormat, USR.RepName, USR.ReportString,IsNull(USR.ReportText,'') As ReportText, " & _
                    " ISNULL(USR.ReportGroupID,'') As ReportGroupID, ISNULL(gm.MainDescr,'') As ReportGroupName, " & _
                    " IsNulL(USR.MoreCriteria,'') As MoreCriteria, ISNULL(USR.ReportFooter,'') As ReportFooter " & _
                    " FROM UserReports USR  " & _
                    " LEFT JOIN GenMst gm on gm.pGenRowID = USR.ReportGroupID " & _
                    " WHERE USR.recEnable= 1 And gm.chrVal1 = '" & ModuleID & "' And IsNull(gm.chrVal2,'1') = '" & SubModuleID & "' "
            strQry &= " AND USR.pRowID IN (SELECT vw.URepID " & _
                "               FROM vwUserReportOnDemand vw " & _
                "               WHERE vw.URepID = USR.pRowID AND vw.ContactType = " & CommonFxn.User.ContactType & " " & _
                "                   AND vw.UserID = '" & CommonFxn.User.ID & "'" & _
                "               )"

            strQry &= " ORDER BY ISNULL(gm.numVal1,0), ISNULL(gm.MainDescr,''), USR.RepName "
            ds = CommonFxn.GetData(strQry)

            strResponseString = ""
            If IsNothing(ds) Then Return strResponseString
            If ds.Tables(0).Rows.Count < 1 Then Return strResponseString

            strResponseString = ""
            strResponseString &= "<table cellspacing='0' cellpadding='1' width='100%' border='0'>"
            'strResponseString &= "<tr><td colspan='2' class='silver BorderTopWhite BorderRightWhite questext2 Bold XXSmall' align='left' valign='middle'>&nbsp;Report Name&nbsp;</td></tr>"

            intLoop = 0
            While intLoop < ds.Tables(0).Rows.Count
                strRepGroupID = Trim(ds.Tables(0).Rows(intLoop).Item("ReportGroupID"))
                strRepGroupName = Trim(ds.Tables(0).Rows(intLoop).Item("ReportGroupName"))
                iRowCount = 0 : blnReportGroupPrint = False
                Do While intLoop < ds.Tables(0).Rows.Count AndAlso strRepGroupID = Trim(ds.Tables(0).Rows(intLoop).Item("ReportGroupID"))
                    ' ---- Print Report Group  -----------------------------------------------
                    If strRepGroupID <> "" AndAlso Not blnReportGroupPrint Then
                        iRowCount = 0
                        strResponseString &= "<tr class='silver' style='height:30px;'>"
                        'strResponseString &= "<td width='1%' align='left' valign='top' class='BG1 BorderLeft BorderBottom'>"
                        ''strResponseString &= "<img style='cursor: pointer; max-width:none;' alt='' " & _
                        ''       " onclick='ShowTreeByID(" & Chr(34) & "ReportSubSystem_" & strRepGroupID & Chr(34) & ")' " & _
                        ''       " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                        ''                "/sysImages/plus.gif' " & _
                        ''       " name='exImgReportSubSystem_" & strRepGroupID & "' id='exImgReportSubSystem_" & strRepGroupID & "' />"
                        'strResponseString &= "</td>"

                        strResponseString &= "<td colspan='2' width='99%' align='left' valign='center' style='padding-left:12px;' class='BG1 HeadingTxt BorderBottom'>"
                        strResponseString &= "" & strRepGroupName & ""
                        strResponseString &= "</td>"
                        strResponseString &= "</tr>"
                        blnReportGroupPrint = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' --- Print Report Name ---------------------------------------------------
                    strResponseString &= "<tr id='exReportSubSystem_" & strRepGroupID & "_" & iRowCount & "' name='exReportSubSystem_" & strRepGroupID & "_" & iRowCount & "' style='display: " & IIf(strRepGroupID <> "", "", "") & ";' >"
                    strAnchor = "javascript:ReportSubSystem_OpenReport(" & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("RepID")) & Chr(34) & ", " _
                        & " " & Chr(34) & FrontObject.FixURL(Trim(ds.Tables(0).Rows(intLoop).Item("ReportString")), False) & Chr(34) & ", " _
                        & " " & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("MoreCriteria")) & Chr(34) & ", " _
                        & " " & Chr(34) & FrontObject.FixURL(Trim(ds.Tables(0).Rows(intLoop).Item("ReportText")), False) & Chr(34) & ", " _
                        & " " & Chr(34) & FrontObject.FixURL(Trim(ds.Tables(0).Rows(intLoop).Item("ReportFooter")), False) & Chr(34) & ", " _
                        & " " & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("URepID")) & Chr(34) & ", " _
                        & " " & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("OptionID")) & Chr(34) & ")"

                    If strRepGroupID <> "" Then strResponseString &= "<td width='1%' align='left' valign='center' class='BorderLeft BorderBottom questions'>&nbsp;&nbsp;&nbsp;</td>"
                    strResponseString &= "<td colspan='" & IIf(strRepGroupID <> "", 1, 2) & "' align='left' valign='center' " _
                        & "  style='cursor: pointer; height:20px;' onclick='" & strAnchor & "' class='" & IIf(strRepGroupID <> "", "", "BorderLeft") & " BorderRight BorderBottom questions'>"
                    '' strResponseString &= "<a class='questions' href='" & strAnchor & "'>&nbsp;" & ds.Tables(0).Rows(intLoop).Item("RepName") & " </a>"
                    strResponseString &= "" & ds.Tables(0).Rows(intLoop).Item("RepName") & "</td></tr>"
                    ' -------------------------------------------------------------------------
                    intLoop += 1
                    iRowCount += 1
                Loop
                ' ---- Save Group Length -------------------------------------------------
                If strRepGroupID <> "" Then strResponseString &= "<input type='hidden' id='hdReportSubSystem_" & strRepGroupID & "_Length' name = 'hdReportSubSystem_" & strRepGroupID & "_Length' value = '" & iRowCount & "' />"
                ' -------------------------------------------------------------------------

            End While

            strResponseString &= "</table>"

            Return strResponseString
        End Function





#End Region

        Private Function BuildAddOnWhere(ByVal RawAddOnWhere As String) As String
            ''@OrderBooking = 1, @VendorOrder = 0, @UserID = ##USERID##, @ContactType = , @IsSrMgmt = , @ContactID = , @AssoContactID = 
            Dim ReturnVal As String = RawAddOnWhere.ToUpper()
            ReturnVal = ReturnVal.Replace("##USERID##", "'" & CommonFxn.User.ID & "'")
            ReturnVal = ReturnVal.Replace("##CONTACTTYPE##", CommonFxn.User.ContactType)
            ReturnVal = ReturnVal.Replace("##ISSRMGMT##", IIf(CommonFxn.User.IsSrMgmt = "True", "1", "0"))
            ReturnVal = ReturnVal.Replace("##CONTACTID##", IIf(CommonFxn.User.ContactID.Trim() = "", "Null", CommonFxn.User.ContactID.Trim()))
            ReturnVal = ReturnVal.Replace("##ASSOCONTACTID##", IIf(CommonFxn.User.AssoContactID.Trim() = "", "Null", CommonFxn.User.AssoContactID.Trim()))



            Return ReturnVal
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ModuleDashboard,BuyerEaseBH.ashx'></script>" & vbNewLine)
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJSX", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("HomePage_JS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/HomePageJS.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("DropdownContentJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/dropdowncontent.js")




            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" LoginUserdtl('AWelcome', 'ALastLogin'); TimeTicker(); " & vbNewLine)


            ' ---- Log ME Out ------------------------------------------------------
            sbScript.Append("function jsLogMeOut() { " & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & ancLogout.ClientID & "', '', 'click','');" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ================ Report Sub-System Functionality =====================
            sbScript.Append("function ReportSubSystem_OpenReport(repID, RpString, RpMore, RpstrText, RpstrFullTextRight, RowID, OptID) {" & vbNewLine)
            sbScript.Append("   var jRepSel = " & IIf(CommonFxn.User.UserPreferences.Item("ReportSelection") > 0, 1, 0) & ", jURL='';" & vbNewLine)

            sbScript.Append("   switch(repID) {" & vbNewLine)
            sbScript.Append("       case 'MIS071':				// PO Periodic Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS072':				// PO Growth Comparison" & vbNewLine)
            sbScript.Append("       case 'ASSOCIATEPROFILE':				// Associate Profile" & vbNewLine)
            sbScript.Append("           window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ReportViewer.aspx?rptType=' + repID + '&OptionID='+OptID+'&ParamInfo=' + RpString + '&MoreCriteria=' + RpMore + '&SetText=' + strTrans(strTrans(RpstrText, '#', '%23'), '&', '%26') +'&FullSetText=' + strTrans(strTrans(RpstrFullTextRight, '#', '%23'), '&', '%26') +'&URepID=' + RowID);" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)

            sbScript.Append("       case 'MIS044':				// PO QA MIS" & vbNewLine)
            sbScript.Append("       case 'MIS054':				// PO Statement" & vbNewLine)
            sbScript.Append("       case 'MIS054PO':			// Vendor PO Statement" & vbNewLine)
            sbScript.Append("       case 'MIS074':				// PO Status Summary" & vbNewLine)
            sbScript.Append("       case 'MIS076':				// Performance Report" & vbNewLine)
            sbScript.Append("       case 'MIS077':				// Delivery Performance - Delay Analysis" & vbNewLine)
            sbScript.Append("       case 'MIS081':              // Order Analysis" & vbNewLine)
            sbScript.Append("       case 'MIS083':				// PO Shipment Summary" & vbNewLine)
            sbScript.Append("       case 'MIS084':				// Bussiness Snapshot" & vbNewLine)
            sbScript.Append("       case 'MIS084A':				// Business Revenue Growth Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS084B':				// On-Time Deliveries Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS084C':				// Claims Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS084D':				// Inspection Summaries" & vbNewLine)
            sbScript.Append("       case 'MIS084E':				// Compliance Status" & vbNewLine)
            sbScript.Append("       case 'MIS085':				// Purchase Order Status" & vbNewLine)
            sbScript.Append("       case 'MIS088':				// PO Periodic Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS055':				// Vendor Performance" & vbNewLine)
            sbScript.Append("       case 'MIS089':				// PO Growth Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS219':				// PO Track Status" & vbNewLine)
            sbScript.Append("       case 'MIS219N':				// PO Pending to Process" & vbNewLine)
            sbScript.Append("       case 'MIS220':				// PO Rejection Count" & vbNewLine)
            sbScript.Append("       case 'MIS230':				// PO Production Planning" & vbNewLine)
            sbScript.Append("       case 'MIS016':				// Vendor (Sample Request) Quotation Analysis" & vbNewLine)
            sbScript.Append("       case 'MIS017':				// Sample Request Statistical Analysis" & vbNewLine)
            sbScript.Append("       case 'MIS018':				// SR Track Status" & vbNewLine)
            sbScript.Append("       case 'MIS018N':				// SR Pending to Process" & vbNewLine)
            sbScript.Append("       case 'MIS020':				// Sample Request Hit Rate" & vbNewLine)
            sbScript.Append("       case 'MIS022':				// Sample Throughput" & vbNewLine)
            sbScript.Append("       case 'MIS021':				// Sample Periodic Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS061':				// Quality Analysis" & vbNewLine)
            sbScript.Append("       case 'MIS062':				// Quality Throughput" & vbNewLine)
            sbScript.Append("       case 'MISItemMst':			// Quality Throughput" & vbNewLine)
            sbScript.Append("       case 'MISASS0':				// Associate Count" & vbNewLine)
            sbScript.Append("       case 'MIS092':				// Payment Ageing" & vbNewLine)
            sbScript.Append("       case 'MIS022C':				// Commission Statement - MIS" & vbNewLine)
            sbScript.Append("       case 'MIS023C':				// Commission Statement - Po Wise" & vbNewLine)
            sbScript.Append("       case 'MIS024C':				// Commission Periodic Comparison - MIS" & vbNewLine)
            sbScript.Append("       case 'MIS025C':				// Commission Periodic Projection - MIS" & vbNewLine)
            sbScript.Append("       case 'MIS070':				// Inspection Planning" & vbNewLine)
            sbScript.Append("       case 'MIS085':				// Customer PO Columnar - MIS" & vbNewLine)
            sbScript.Append("       case 'MIS217ITEM':			// Customer PO Tracking Statement (Item Wise) " & vbNewLine)
            sbScript.Append("       case 'MIS_CashReq':			// Cash Requirement MIS Report " & vbNewLine)
            sbScript.Append("       case 'MIS_MRP27':			// Cash Requirement MIS Report " & vbNewLine)
            sbScript.Append("       case 'MIS172':			    // Technician Work Status " & vbNewLine)
            sbScript.Append("       case 'STK078':				// Stock Ledger" & vbNewLine)
            sbScript.Append("       case 'STK079':				// Stock Ledger - RM" & vbNewLine)
            sbScript.Append("       case 'STK080':				// Location wise Stock in-hand" & vbNewLine)
            sbScript.Append("       case 'STK083':				// Location wise Stock in-hand - RM" & vbNewLine)
            sbScript.Append("       case 'STK081':				// Stock Age Analysis" & vbNewLine)
            sbScript.Append("       case 'STK084':				// Stock Age Analysis - RM" & vbNewLine)
            sbScript.Append("       case 'Ven011':				// Style Master Listing - 2 " & vbNewLine)
            sbScript.Append("       case 'MIS_CASHFLOWCOMP':	// Cash Flow for Company  " & vbNewLine)
            sbScript.Append("       case 'MIS_CASHFLOWAGENT':	// Cash Flow for Agent  " & vbNewLine)
            sbScript.Append("       case 'MIS026C':				// Commission Reciept Priodic compersion  " & vbNewLine)
            sbScript.Append("       case 'COSTSHEET':			// Cast Sheet " & vbNewLine)
            sbScript.Append("       case 'MIS_TaskToDo':		// Task To Do Advance " & vbNewLine)
            sbScript.Append("       case 'STK090':	            // Stock Material Tracking  " & vbNewLine)
            sbScript.Append("       case 'MIS_MRP27':	            // MRP Profitability Report  " & vbNewLine)
            sbScript.Append("       case 'MIS_WIP':	            // WIP " & vbNewLine)
            sbScript.Append("           jURL = '" + CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "' +  ((jRepSel>0) ? '/Helps/SelectionCriteria.aspx' : '/Reports/Specialdttohtml.aspx');" & vbNewLine)
            sbScript.Append("           window.open(jURL + '?ParamInfo=' + repID + '&OptionID='+OptID+'&setDefValue=' + RpString + '&SetText=&SearchID=&SearchText=&SearchGo=&MoreCriteria=' + RpMore + '&SetText=' + strTrans(strTrans(RpstrText, '#', '%23'), '&', '%26') +'&FullSetText=' + strTrans(strTrans(RpstrFullTextRight, '#', '%23'), '&', '%26') +'&URepID=' + RowID);" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)

            sbScript.Append("       case 'PM001':				// PM Tracker" & vbNewLine)
            '' sbScript.Append("           parent.location = '../PMTracker/PMTrackerList.aspx?ParamInfo=" & strRepID & "&OptionID=" & strOptionID & "&CommunityID=" & strCommunityID & "&setDefValue='+strParamString+'&SetText='+strText+'&FullSetText='+strFullTextRight+'&SearchID=&SearchText=<%=strSearchText%>&MoreCriteria=<%=strMoreCriteria%>&NavSearch=&EntryMode=2';" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)

            sbScript.Append("       default:" & vbNewLine)
            sbScript.Append("       jURL = '" + CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "' + ((jRepSel>0) ? " & "'/Helps/SelectionCriteria.aspx' : '/Reports/DtToHtml.aspx');" & vbNewLine)
            sbScript.Append("       window.open(jURL + '?ParamInfo=' + repID + '&OptionID='+OptID+'&setDefValue=' + RpString + '&SetText=&SearchID=&SearchText=&SearchGo=&MoreCriteria=' + RpMore + '&SetText=' + strTrans(strTrans(RpstrText, '#', '%23'), '&', '%26') +'&FullSetText=' + strTrans(strTrans(RpstrFullTextRight, '#', '%23'), '&', '%26') +'&URepID=' + RowID);" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("   } // switch " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '// ======================================================================

            sbScript.Append("function UserDetailSelection()" & vbNewLine)
            sbScript.Append("{" & vbNewLine)
            'sbScript.Append(" SetValueByID('divLogOut_Table','html','" & FrontObject.FixJSText(FrontObject.GetUserDetailSection()) & "');  " & vbNewLine)
            sbScript.Append("   dropdowncontent.init('lnkLogout', 'left-bottom', 500, 'mouseover');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            'sbScript.Append(" function OpenMailForm() {" & vbNewLine)
            'sbScript.Append(" alert('hell');" & vbNewLine)
            'sbScript.Append(" var url=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & " ;" & vbNewLine)
            'sbScript.Append(" alert(url);" & vbNewLine)
            'sbScript.Append(" OpenFormParamEx(url + '/Helps/MailHelpForm.aspx', '_blank', 'toolbar=no, status=yes, scrollbars=yes, left=200, width=250, height=250', 0);" & vbNewLine)
            'sbScript.Append(" }" & vbNewLine)
            sbScript.Append(" UserDetailSelection(); " & vbNewLine)
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

    End Class

End Namespace
