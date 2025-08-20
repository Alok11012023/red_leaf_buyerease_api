Imports C1.Web.UI.Controls.C1Expander
Imports System.Web.Services
Imports System.Web.Script.Services
Imports System.Collections.Generic

Namespace BuyerEaseBH
    Partial Public Class UserControl_LinkUserControl
        Inherits System.Web.UI.UserControl
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet

        Private _ControlCaption As String
        Public Property ControlCaption() As String
            Get
                Return _ControlCaption
            End Get
            Set(ByVal value As String)
                _ControlCaption = value
            End Set
        End Property

        Private _ReportID As String
        Public Property ReportID() As String
            Get
                Return _ReportID
            End Get
            Set(ByVal value As String)
                _ReportID = value
            End Set
        End Property

        Private _ModuleID As String
        Public Property ModuleID() As String
            Get
                Return _ModuleID
            End Get
            Set(ByVal value As String)
                _ModuleID = value
            End Set
        End Property
        Private _Height As Integer
        Public Property Height() As Integer
            Get
                Return _Height
            End Get
            Set(ByVal value As Integer)
                _Height = value
            End Set
        End Property
        Private _Width As Integer
        Public Property Width() As Integer
            Get
                Return _Width
            End Get
            Set(ByVal value As Integer)
                _Width = value
            End Set
        End Property
        Private _CountEnabled As Integer
        Public Property CountEnabled() As Integer
            Get
                Return _CountEnabled
            End Get
            Set(ByVal value As Integer)
                _CountEnabled = value
            End Set
        End Property

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)

            '' ----- Load Module Features ------------------------------------------------------------------------
            Dim ds As DataSet
            Dim strQry As String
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
            If ds.Tables.Count < 0 Or ds.Tables(0).Rows.Count < 0 Then Return
            '' ---------------------------------------------------------------------------------------------------

            '' ----- Identify Table Size -------------------------------------------------------------------------
            Dim maxRow, maxCol As Integer
            maxRow = FrontObject.ComputeDataTable(ds.Tables(0), "MAX(Rows)", "1=1")
            maxCol = FrontObject.ComputeDataTable(ds.Tables(0), "MAX(Cols)", "1=1")
            '' ---------------------------------------------------------------------------------------------------

            tblReport.CellPadding = 2
            tblReport.CellSpacing = 0
            tblReport.Style.Add("width", "100%")
            Dim fc As New System.Web.UI.WebControls.UnitConverter()

            For i As Integer = 1 To maxRow
                Dim tr As New TableRow()
                For j As Integer = 1 To maxCol
                    Dim td As New TableCell()
                    'td.Width = fc.ConvertFromString("2px")
                    'td.Height = fc.ConvertFromString("2px")
                    td.Text = "&nbsp;"
                    tr.Cells.Add(td)
                Next
                tblReport.Rows.Add(tr)
            Next


            For i As Integer = 0 To ds.Tables(0).Rows.Count - 1
                Dim td As New TableCell()
                Dim tCol, tRow As Integer
                tCol = ds.Tables(0).Rows(i)("Col") - 1
                tRow = ds.Tables(0).Rows(i)("Row") - 1
                td = tblReport.Rows(tRow).Cells(tCol)
                td.Text = ""
                'td.Style.Add("padding-left", "12px")
                If ds.Tables(0).Rows(i)("IsFeature") < 1 AndAlso ds.Tables(0).Rows(i)("isButton") <> 1 Then
                    'tblReport.Rows(tRow).Visible = False
                    tblReport.Rows(tRow).Style.Add("display", "none")
                    Continue For
                End If
                If ds.Tables(0).Rows(i)("isButton") = 1 Then
                    Dim nBtn As New System.Web.UI.HtmlControls.HtmlButton()

                    nBtn.InnerText = ds.Tables(0).Rows(i)("LinkName")
                    If (ds.Tables(0).Rows(i)("Height").ToString() <> "" And ds.Tables(0).Rows(i)("Height").ToString() <> "0") Then
                        nBtn.Style.Add("Height", ds.Tables(0).Rows(i)("Height").ToString() & "px")
                    End If
                    If (ds.Tables(0).Rows(i)("Width").ToString() <> "" And ds.Tables(0).Rows(i)("Width").ToString() <> "0") Then
                        nBtn.Style.Add("Width", ds.Tables(0).Rows(i)("Width").ToString() & "px")
                    End If
                    CountEnabled = CountEnabled + ds.Tables(0).Rows(i)("IsRight")

                    'nBtn.Attributes.Add("class", "InputButtonBorderWhite")
                    nBtn.Attributes.Add("class", "InputBtn1")

                    nBtn.Style.Add("Margin-Left", "2px")
                    nBtn.Style.Add("Margin-Right", "2px")

                    If ds.Tables(0).Rows(i)("URL") = "" Or ds.Tables(0).Rows(i)("IsRight") < 1 Then
                        nBtn.Disabled = True
                    Else
                        nBtn.Attributes.Add("onclick", ds.Tables(0).Rows(i)("URL").ToString())
                    End If

                    td.Controls.Add(nBtn)
                Else
                    CountEnabled = CountEnabled + ds.Tables(0).Rows(i)("IsRight")

                    Dim nBtn As New HyperLink()
                    nBtn.Text = ds.Tables(0).Rows(i)("LinkName")
                    If (ds.Tables(0).Rows(i)("Height").ToString() <> "" And ds.Tables(0).Rows(i)("Height").ToString() <> "0") Then
                        nBtn.Height = fc.ConvertFromString(ds.Tables(0).Rows(i)("Height").ToString())
                        nBtn.Style.Add("line-height", nBtn.Height.ToString())
                    End If
                    If (ds.Tables(0).Rows(i)("Width").ToString() <> "" And ds.Tables(0).Rows(i)("Width").ToString() <> "0") Then
                        nBtn.Width = fc.ConvertFromString(ds.Tables(0).Rows(i)("Width").ToString())
                    End If


                    nBtn.ToolTip = ds.Tables(0).Rows(i)("Description")
                    If ds.Tables(0).Rows(i)("URL") = "" Or ds.Tables(0).Rows(i)("IsRight") < 1 Then
                        nBtn.Enabled = False
                    End If
                    nBtn.NavigateUrl = ds.Tables(0).Rows(i)("URL")
                    'nBtn.CssClass = "AncHomePage"
                    nBtn.CssClass = "lnk"
                    td.Style.Add("border", "1px solid #cccccc")
                    td.Style.Add("padding-left", "12px")
                    td.VerticalAlign = VerticalAlign.Middle
                    td.Controls.Add(nBtn)
                End If

                td.HorizontalAlign = IIf(ds.Tables(0).Rows(i)("HAlign") = 0, HorizontalAlign.Left, IIf(ds.Tables(0).Rows(i)("HAlign") = 2, HorizontalAlign.Right, HorizontalAlign.Center))
                td.VerticalAlign = IIf(ds.Tables(0).Rows(i)("VAlign") = 0, VerticalAlign.Top, IIf(ds.Tables(0).Rows(i)("VAlign") = 2, VerticalAlign.Bottom, VerticalAlign.Middle))

                td.ColumnSpan = ds.Tables(0).Rows(i)("ColSpan")
                td.RowSpan = ds.Tables(0).Rows(i)("RowSpan")
                If td.ColumnSpan > 0 Then
                    For cl As Integer = tCol + (td.ColumnSpan - 1) To tCol + 1 Step -1
                        tblReport.Rows(tRow).Cells.RemoveAt(cl)
                    Next
                End If
                If td.RowSpan > 0 Then
                    For cl As Integer = tRow + (td.RowSpan - 1) To tRow + 1 Step -1
                        tblReport.Rows(cl).Cells.RemoveAt(tCol)
                    Next
                End If

            Next

            If ControlCaption <> "" Then
                Dim pnl As New Panel()
                Dim tblPnl As New Table()
                Dim tr As New TableRow()
                Dim td As New TableCell()
                Dim lblCaption As New Label()
                tblPnl.Style.Add("width", "100%")
                tblPnl.CellSpacing = 0
                tblPnl.CellPadding = 0
                lblCaption.Text = ControlCaption
                'lblCaption.BackColor = Drawing.Color.LightYellow
                'lblCaption.Font.Bold = True
                lblCaption.Font.Underline = False
                'lblCaption.ForeColor = Drawing.Color.DarkGray
                'lblCaption.Font.Size = 10

                lblCaption.Style.Add("width", "100%")
                td.Controls.Add(lblCaption)


                td.Style.Add("width", "100%")
                td.CssClass = "BG1 HeadingTxt"
                'td.BackColor = Drawing.Color.LightYellow
                td.HorizontalAlign = HorizontalAlign.Center
                td.VerticalAlign = VerticalAlign.Middle
                tr.Cells.Add(td)
                td.Style.Add("width", "100%")


                Dim tr1 As New TableRow()
                Dim td1 As New TableCell()
                tblReport.Width = fc.ConvertFromString((Width * 0.9).ToString())
                tblReport.Height = fc.ConvertFromString((Height * 0.4).ToString())

                td1.Controls.Add(tblReport)
                td1.HorizontalAlign = HorizontalAlign.Center
                td1.VerticalAlign = VerticalAlign.Middle

                tr1.Cells.Add(td1)

                tblPnl.Rows.Add(tr)
                pnl.Height = fc.ConvertFromString(Height.ToString())
                pnl.Width = fc.ConvertFromString(Width.ToString())

                tblReport.BorderColor = Drawing.Color.LightGray
                tblReport.BackColor = Drawing.Color.FromArgb(240, 240, 240)
                tblReport.CellPadding = 2
                pnl.BorderStyle = BorderStyle.Solid
                pnl.BorderWidth = 0
                pnl.ScrollBars = ScrollBars.Auto
                pnl.HorizontalAlign = HorizontalAlign.Center
                pnl.BorderColor = Drawing.Color.LightGray

                tblPnl.Rows.Add(tr)
                tblPnl.Rows.Add(tr1)
                pnl.Controls.Add(tblPnl)
                Me.Controls.Add(pnl)

            Else
                tblReport.Height = fc.ConvertFromString(Height.ToString())
                tblReport.Width = fc.ConvertFromString(Width.ToString())
            End If

        End Sub

        'Protected Sub gvReport_RowDataBound(ByVal sender As Object, ByVal e As C1.Web.UI.Controls.C1GridView.C1GridViewRowEventArgs) Handles gvReport.RowDataBound
        '    If e.Row.RowType = C1GridView.C1GridViewRowType.Header Then
        '        e.Row.Cells(1).Style.Add("Border-Right", "solid 1px black")
        '        e.Row.Cells(1).Style.Add("Font-Bold", "True")
        '        Return
        '    End If

        '    Dim hlnk As New HyperLink()
        '    hlnk.Text = e.Row.Cells(1).Text
        '    hlnk.NavigateUrl = Link.Replace("##ID##", e.Row.Cells(0).Text)
        '    hlnk.Visible = True
        '    e.Row.Cells(1).Controls.Add(hlnk)
        '    e.Row.Cells(1).Style.Add("Border-Right", "solid 1px")

        'End Sub
    End Class
End Namespace