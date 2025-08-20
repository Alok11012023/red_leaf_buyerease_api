Imports C1GridView = C1.Web.UI.Controls.C1GridView
Imports C1.Web.UI.Controls.C1Expander

Namespace BuyerEaseBH
    Partial Public Class UserControl_ReportUserControl
        Inherits System.Web.UI.UserControl
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet
        Private ArrList As New ArrayList
        Private LinkOnColumn As String = ""
       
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
#End Region

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load


            CommonFxn = Session("CommonFxn")
            FrontObject = New Buyereasebh.FrontCommon(CommonFxn)
            If IsDBNull(SpName) Or SpName = "" Then Return
          

            ds = CommonFxn.GetData("Exec  " & SpName & " " & Addonwhere)

            Dim i, j, k As Integer
            gvReport.Columns.Clear()
            gvReport.AutoGenerateColumns = False
            j = 0
            For i = 0 To ds.Tables(0).Columns.Count - 1


                Dim col As New C1GridView.C1BoundField()
                Dim colNames, ArrcolAligns As String()
                col.HeaderText = ds.Tables(0).Columns(i).ColumnName
                Dim f As New System.Web.UI.WebControls.UnitConverter()
                col.Visible = Not ds.Tables(0).Columns(i).ColumnName.StartsWith("hd") And ShowCols.IndexOf(ds.Tables(0).Columns(i).ColumnName) >= 0
                If (Not col.Visible) Then
                    ArrList.Add(ds.Tables(0).Columns(i).ColumnName + "," + i.ToString())
                End If
                If (("__" & CountColCaption).IndexOf(ds.Tables(0).Columns(i).ColumnName) > 0) Then
                    LinkOnColumn = LinkOnColumn & "," & i.ToString()
                End If


                If Not IsDBNull(TextColCaption) And TextColCaption <> "" And col.Visible = True Then
                    colNames = TextColCaption.Split(",")
                    arrColWidth = ColWidths.Split(",")
                    ArrcolAligns = ColAligns.Split(",")
                    col.HeaderText = colNames(j)
                    col.ItemStyle.HorizontalAlign = IIf(ArrcolAligns(j) = "0", HorizontalAlign.Left, IIf(ArrcolAligns(j) = "2", HorizontalAlign.Right, HorizontalAlign.Center))
                    col.ItemStyle.Width = arrColWidth(j)
                    col.ItemStyle.Wrap = True
                    j = j + 1
                End If


                gvReport.ShowHeader = (ShowHeader > 0)


                col.HeaderStyle.BackColor = Drawing.Color.Silver
                col.HeaderStyle.BorderStyle = BorderStyle.Solid
                col.HeaderStyle.BorderWidth = 1
                col.HeaderStyle.Font.Bold = False
                col.HeaderStyle.Font.Size = 5
                col.HeaderStyle.Wrap = False




                '' col.ItemStyle.Width = IIf(ds.Tables(0).Columns(i).ColumnName.StartsWith("hd"), f.ConvertFromString("0"), f.ConvertFromString("100"))
                col.DataField = ds.Tables(0).Columns(i).ColumnName
                If InStr(CommonFxn.doubleDataTypes, "--" & LCase(ds.Tables(0).Columns(i).DataType.Name) & "--") > 0 Then
                    col.DataFormatString = "{0:C2}"

                End If
                If InStr(CommonFxn.intDataTypes, "--" & LCase(ds.Tables(0).Columns(i).DataType.Name) & "--") > 0 Then
                    col.DataFormatString = "{0:N0}"
                End If

                gvReport.Columns.Add(col)
            Next
            gvReport.DataSource = ds.Tables(0)
            gvReport.DataBind()

            If ControlCaption <> "" Then
                Dim Expander As New C1Expander()
                Dim pnlContent As New Panel
                Expander.ExpandDirection = C1ExpandDirection.Bottom
                Expander.ExpandEasing = C1.Web.UI.Easing.EaseInElastic

                Dim iT As New System.Web.UI.TemplateBuilder()
                iT.AllowWhitespaceLiterals()
                iT.AppendLiteralString("<table width=100%><tr><td align=center nowrap=true><b> " + ControlCaption + "</b></td><tr></table>")
                iT.Text = ControlCaption
                Expander.Header = iT
                Expander.Expanded = True
                Expander.DisplayVisible = True
                Expander.ContentPanel.Direction = ContentDirection.LeftToRight
                'pnlContent.Width = (Width * 99) / 100
                'pnlContent.Height = Height - 40
                'pnlContent.Controls.Add(gvReport)


                Expander.ContentPanel.Controls.Add(gvReport)
                Me.Controls.Add(Expander)
                Expander.Height = Height
                Expander.Width = Width
                ''gvReport.Height = Height - 45
                gvReport.Width = Width - 5
                
            Else
                gvReport.Height = Height
                gvReport.Width = Width
            End If
            Me.Height = Height
            Me.Width = Width
        End Sub

        Protected Sub gvReport_RowDataBound(ByVal sender As Object, ByVal e As C1.Web.UI.Controls.C1GridView.C1GridViewRowEventArgs) Handles gvReport.RowDataBound



   

            For i As Integer = 0 To e.Row.Cells.Count - 1
                e.Row.Cells(i).Style.Add("Font-Size", "9px")
                e.Row.Cells(i).Style.Add("Border-Right", "solid 1px")


            Next
            Dim arrLinkCols As String()
            arrLinkCols = LinkOnColumn.Split(",")
            Dim NaviagateLink As String = BuildNavigateLink(e.Row)

            For jLoop As Integer = 0 To arrLinkCols.Length - 1
                If arrLinkCols(jLoop) = "" Then Continue For
                Dim hlnk As New HyperLink()
                hlnk.Text = e.Row.Cells(arrLinkCols(jLoop)).Text
                hlnk.Font.Size = 7
                hlnk.NavigateUrl = NaviagateLink
                hlnk.CssClass = "AncHomePage"
                hlnk.Visible = True
                e.Row.Cells(arrLinkCols(jLoop)).Controls.Add(hlnk)
                e.Row.Cells(arrLinkCols(jLoop)).Style.Add("Border-Right", "solid 1px")
            Next
            

        End Sub

        Private Function BuildNavigateLink(Row As C1GridView.C1GridViewRow) As String
            Dim arrIds As String() = IdColumn.Split(",")
            Dim tempLink As String
            tempLink = Link
            For Iloop As Integer = 0 To arrIds.Length - 1

                For zLoop As Integer = 0 To ArrList.Count - 1
                    Dim arrIds2 As String() = ArrList(zLoop).Split(",")
                    If arrIds2(0) = arrIds(Iloop) Then
                        If (Row.Cells(arrIds2(1)).Text.Length > 4) Then
                            If "__&nbs__YYY9__ZZZ9__".IndexOf(Row.Cells(arrIds2(1)).Text.Substring(0, 4)) < 0 Then
                                If arrIds(Iloop).IndexOf("Date") > 0 Then

                                    tempLink = tempLink.Replace("##" + arrIds(Iloop) + "##", CommonFxn.DateCheck.DateToString(Convert.ToDateTime(Row.Cells(arrIds2(1)).Text), CommonFxn.User.UserPreferences("DateFormat")))
                                Else
                                    tempLink = tempLink.Replace("##" + arrIds(Iloop) + "##", Row.Cells(arrIds2(1)).Text)
                                End If

                            ElseIf Row.Cells(arrIds2(1)).Text.Substring(0, 4) = "ZZZ9" Then
                                tempLink = tempLink.Replace("##" + arrIds(Iloop) + "##", "")
                            Else
                                tempLink = ""
                            End If
                        Else
                            tempLink = tempLink.Replace("##" + arrIds(Iloop) + "##", Row.Cells(arrIds2(1)).Text)
                        End If

                    End If
                Next
            Next
            Return tempLink
        End Function

    End Class
End Namespace