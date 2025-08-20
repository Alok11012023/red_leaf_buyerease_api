Imports C1.Web.UI.Controls.C1Expander
Imports System.Web.Services
Imports System.Web.Script.Services
Imports System.Collections.Generic

Namespace BuyerEaseBH
    Partial Public Class UserControl_ReportUserControlNew
        Inherits System.Web.UI.UserControl
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet
        Private sColList As String
#Region " Properties "
        Private _Addonwhere As String
        Dim arrColWidth As String()

        Public Property Addonwhere() As String
            Get
                Return _Addonwhere
            End Get
            Set(ByVal value As String)
                _Addonwhere = value
            End Set
        End Property

        Private _SpName As String
        Public Property SpName() As String
            Get
                Return _SpName
            End Get
            Set(ByVal value As String)
                _SpName = value
            End Set
        End Property

        Private _ColWidths As String
        Public Property ColWidths() As String
            Get
                Return _ColWidths
            End Get
            Set(ByVal value As String)
                _ColWidths = value
            End Set
        End Property
        Private _ColAligns As String
        Public Property ColAligns() As String
            Get
                Return _ColAligns
            End Get
            Set(ByVal value As String)
                _ColAligns = value
            End Set
        End Property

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

        Private _TextColCaption As String
        Public Property TextColCaption() As String
            Get
                Return _TextColCaption
            End Get
            Set(ByVal value As String)
                _TextColCaption = value
            End Set
        End Property
        Private _ShowCols As String
        Public Property ShowCols() As String
            Get
                Return _ShowCols
            End Get
            Set(ByVal value As String)
                _ShowCols = value
            End Set
        End Property
        Private _CountColCaption As String
        Public Property CountColCaption() As String
            Get
                Return _CountColCaption
            End Get
            Set(ByVal value As String)
                _CountColCaption = value
            End Set
        End Property

        Private _Link As String
        Public Property Link() As String
            Get
                Return _Link
            End Get
            Set(ByVal value As String)
                _Link = value
            End Set
        End Property
        Private _IdColumn As String
        Public Property IdColumn() As String
            Get
                Return _IdColumn
            End Get
            Set(ByVal value As String)
                _IdColumn = value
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
        Private _ShowHeader As Integer
        Public Property ShowHeader() As Integer
            Get
                Return _ShowHeader
            End Get
            Set(ByVal value As Integer)
                _ShowHeader = value
            End Set
        End Property
        Private LinkOnColumn As String = ""
#End Region
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            tblReport.CellPadding = 0
            tblReport.CellSpacing = 0
            tblReport.Style.Add("width", "100%")

          


            Dim fc As New System.Web.UI.WebControls.UnitConverter()
            If ControlCaption <> "" Then
                Dim pnl As New Panel()
                Dim tblPnl As New Table()
                Dim tr As New TableRow()
                Dim td As New TableCell()
                Dim lblCaption As New Label()
                tblPnl.Style.Add("width", "100%")
                tblPnl.CellSpacing = 0
                lblCaption.Text = ControlCaption
                'lblCaption.Font.Bold = True
                lblCaption.Font.Underline = False
               

                lblCaption.Style.Add("width", "100%")
                td.Controls.Add(lblCaption)


                td.Style.Add("width", "100%")
                td.CssClass = "BG1 HeadingTxt"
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
                pnl.CssClass = "ShadowBorder"
                pnl.ScrollBars = ScrollBars.Auto
                pnl.HorizontalAlign = HorizontalAlign.Center

                tblPnl.Rows.Add(tr)
                tblPnl.Rows.Add(tr1)
                pnl.Controls.Add(tblPnl)
                Me.Controls.Add(pnl)

            Else
                tblReport.Height = fc.ConvertFromString(Height.ToString())
                tblReport.Width = fc.ConvertFromString(Width.ToString())
            End If

            If IsDBNull(SpName) Or SpName = "" Then Return
            ds = CommonFxn.GetData("Exec  " & SpName & " " & Addonwhere)
            If IsNothing(ds) Then Return
            'Header Part--Display Start
            Dim k As Integer = 0 : Dim blnColDisplay, blnLeftBorder As Boolean
            sColList = "__"
            Dim tr_hdr As New TableRow()
            Dim colNames, ArrcolAligns As String()
            For C = 0 To ds.Tables(0).Columns.Count - 1
                Dim td As New TableCell()
                blnColDisplay = Not ds.Tables(0).Columns(C).ColumnName.StartsWith("hd") And ShowCols.IndexOf(ds.Tables(0).Columns(C).ColumnName) >= 0
                td.VerticalAlign = VerticalAlign.Middle
                td.Text = ds.Tables(0).Columns(C).ColumnName
                td.Style.Add("height", "21px")
                td.Style.Add("padding", "2px")

                If Not IsDBNull(TextColCaption) And TextColCaption <> "" And blnColDisplay Then
                    colNames = TextColCaption.Split(",")
                    arrColWidth = ColWidths.Split(",")
                    ArrcolAligns = ColAligns.Split(",")
                    td.Text = colNames(k)
                    td.Style.Add("padding-left", "10px")
                    td.HorizontalAlign = IIf(ArrcolAligns(k) = "0", HorizontalAlign.Left, IIf(ArrcolAligns(k) = "2", HorizontalAlign.Right, HorizontalAlign.Center))
                    td.VerticalAlign = VerticalAlign.Middle
                    td.Width = arrColWidth(k)
                    td.Wrap = True
                    k = k + 1
                End If

                td.Font.Bold = True
                td.ForeColor = Drawing.Color.FromArgb(30, 30, 30)
                td.Font.Size = 8
                td.Wrap = False
                If Not blnColDisplay Then sColList &= ds.Tables(0).Columns(C).ColumnName & "__"
                td.CssClass = "BorderTopSilver BorderBottomSilver BorderRightSilver Bold XXSmall" & IIf(Not blnLeftBorder And blnColDisplay, " BorderLeftSilver", "")
                If blnColDisplay And Not blnLeftBorder Then blnLeftBorder = True
                If blnColDisplay Then tr_hdr.Cells.Add(td)
            Next
            tr_hdr.CssClass = "silver"
            tblReport.Rows.Add(tr_hdr)
            'Header Part--Display End



            'Detail Part--Display Start
            Dim arrLinkCols As String()

            For R = 0 To ds.Tables(0).Rows.Count - 1
                Dim tr_dtl As New TableRow()
                Dim Txt As String = ""
                blnColDisplay = False : k = 0 : blnLeftBorder = False

                arrLinkCols = LinkOnColumn.Split(",")

                For C = 0 To ds.Tables(0).Columns.Count - 1
                    Dim td As New TableCell()
                    blnColDisplay = Not ds.Tables(0).Columns(C).ColumnName.StartsWith("hd") And ShowCols.IndexOf(ds.Tables(0).Columns(C).ColumnName) >= 0
                    td.VerticalAlign = VerticalAlign.Middle
                    td.Style.Add("padding", "2px")
                    td.Style.Add("height", "21px")

                  
                    'Format(dtTemp.Rows(i).Item("OrderPrice"), "##,##0.00;(##,###.00)")
                    If IsDBNull(ds.Tables(0).Rows(R).Item(ds.Tables(0).Columns(C).ColumnName)) Then
                        Txt = ""
                    Else
                        Txt = ds.Tables(0).Rows(R).Item(ds.Tables(0).Columns(C).ColumnName)
                    End If


                    If InStr(CommonFxn.doubleDataTypes, "--" & LCase(ds.Tables(0).Columns(C).DataType.Name) & "--") > 0 Then
                        If Not IsDBNull(ds.Tables(0).Rows(R).Item(ds.Tables(0).Columns(C).ColumnName)) Then
                            Txt = Format(ds.Tables(0).Rows(R).Item(ds.Tables(0).Columns(C).ColumnName), "##,##0.00;(##,###.00)")
                        End If

                    End If
                    If InStr(CommonFxn.intDataTypes, "--" & LCase(ds.Tables(0).Columns(C).DataType.Name) & "--") > 0 Then
                        If IsDBNull(ds.Tables(0).Rows(R).Item(ds.Tables(0).Columns(C).ColumnName)) Then
                            Txt = ""
                        Else
                            Txt = ds.Tables(0).Rows(R).Item(ds.Tables(0).Columns(C).ColumnName)
                        End If
                    End If
                    If Not IsDBNull(TextColCaption) And TextColCaption <> "" And blnColDisplay Then
                        arrColWidth = ColWidths.Split(",")
                        ArrcolAligns = ColAligns.Split(",")
                        td.HorizontalAlign = IIf(ArrcolAligns(k) = "0", HorizontalAlign.Left, IIf(ArrcolAligns(k) = "2", HorizontalAlign.Right, HorizontalAlign.Center))
                        td.Width = arrColWidth(k)
                        k = k + 1
                    End If

                    td.Text = Txt
                    td.Style.Add("padding-left", "12px")
                    'Link Column
                    If (("__" & CountColCaption).IndexOf(ds.Tables(0).Columns(C).ColumnName) > 0) Then
                        Dim nBtn As New HyperLink()
                        nBtn.CssClass = "AncHomePage"
                        nBtn.Font.Size = 8
                        nBtn.NavigateUrl = BuildNavigateLink(ds.Tables(0).Rows(R))
                        nBtn.Text = Txt
                        td.Controls.Add(nBtn)
                    End If
                    'Link Column

                    td.CssClass = "questext BorderRightSilver BorderBottomSilver" & IIf(blnColDisplay And Not blnLeftBorder, " BorderLeftSilver", "")
                    If blnColDisplay And Not blnLeftBorder Then blnLeftBorder = True
                    If blnColDisplay Then tr_dtl.Cells.Add(td)
                Next



                tblReport.Rows.Add(tr_dtl)
            Next
            'Detail Part--Display End

        End Sub

        Private Function BuildNavigateLink(ByVal dr As DataRow) As String
            Dim arrIds As String() = IdColumn.Split(",")
            Dim tempLink As String
            tempLink = Link
            For Iloop As Integer = 0 To arrIds.Length - 1

                If sColList.IndexOf(arrIds(Iloop)) < 1 Then Continue For


                If (dr.Item(arrIds(Iloop)).ToString().Length > 4) Then
                    If "__&nbs__YYY9__ZZZ9__".IndexOf(dr.Item(arrIds(Iloop)).ToString().Substring(0, 4)) < 0 Then
                        If arrIds(Iloop).IndexOf("Date") > 0 Then
                            tempLink = tempLink.Replace("##" + arrIds(Iloop) + "##", CommonFxn.DateCheck.DateToString(dr.Item(arrIds(Iloop)), CommonFxn.User.UserPreferences("DateFormat")))
                        Else
                            tempLink = tempLink.Replace("##" + arrIds(Iloop) + "##", dr.Item(arrIds(Iloop)).ToString())
                        End If
                    ElseIf dr.Item(arrIds(Iloop)).ToString().Substring(0, 4) = "ZZZ9" Then
                        tempLink = tempLink.Replace("##" + arrIds(Iloop) + "##", "")
                    Else
                        tempLink = ""
                    End If
                Else
                    tempLink = tempLink.Replace("##" + arrIds(Iloop) + "##", dr.Item(arrIds(Iloop)).ToString())
                End If


            Next

            Return tempLink
        End Function
    End Class
End Namespace