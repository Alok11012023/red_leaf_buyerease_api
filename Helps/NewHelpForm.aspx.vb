Imports C1GridView = C1.Web.UI.Controls.C1GridView
Imports C1.Web.UI.Controls.C1GridView
Imports System.Collections.Generic

Namespace BuyerEaseBH
    Partial Class Helps_NewHelpForm
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Private aGridView As C1.Web.UI.Controls.C1GridView.C1GridView()
        Private _AdditionalParameters As Dictionary(Of String, ArrayList)

        Private flag As Boolean = False



        Public Sub bind()
            Dim HelpId As String = Request("ID").Trim()
            If (String.IsNullOrEmpty(HelpId)) Then Return
            Dim helpData As DataSet
            If (ViewState("HelpID") Is Nothing) Then
                ViewState("HelpID") = ""
            End If

            If (ViewState("Data") Is Nothing Or ViewState("HelpID").Trim() <> HelpId) Then

                Dim helpDetails As DataSet
                helpDetails = CommonFxn.GetData("SELECT HelpId, OptionID, SelectionType, Caption, Query, ShowColumn, LinkOn, AddLink, EditLink, SearchOn, SearchCol, " & _
                                  " HelpString, UsedIn, SysDt FROM sysHelpSubSystem where helpId='" & HelpId & "' ")
                If (helpDetails Is Nothing) Then Return


                ViewState("SelectionType") = helpDetails.Tables(0).Rows(0)("SelectionType")
                ViewState("Caption") = helpDetails.Tables(0).Rows(0)("Caption").Trim()
                ViewState("Query") = helpDetails.Tables(0).Rows(0)("Query").Trim()
                ViewState("ShowColumn") = helpDetails.Tables(0).Rows(0)("ShowColumn").Trim()
                ViewState("LinkOn") = helpDetails.Tables(0).Rows(0)("LinkOn").Trim()
                ViewState("SearchOn") = helpDetails.Tables(0).Rows(0)("SearchOn").Trim()
                ViewState("SearchCol") = helpDetails.Tables(0).Rows(0)("SearchCol").Trim()

                Dim Query As String = ViewState("Query").Trim()
                helpData = CommonFxn.GetData(Query)
                If (helpData Is Nothing) Then Return
                ViewState("Data") = helpData
                ViewState("HelpID") = HelpId

                ViewState("hdColDescr") = ViewState("LinkOn")
            Else
                helpData = DirectCast(ViewState("Data"), DataSet)
            End If

            HelpCaption.Text = ViewState("Caption").Trim()

            gdvHelp.DataSource = helpData.Tables(0).DefaultView

            Dim ShowColumn As String = ViewState("ShowColumn").Trim()
            Dim LinkOn As String = ViewState("LinkOn").Trim()

            Dim arrcols As String() = ShowColumn.Split(",")

            If (gdvHelp.Columns.Count <> arrcols.Length) Then


                gdvHelp.Columns.Clear()
                For i As Integer = 0 To arrcols.Length - 1

                    Dim HelpColums As New C1.Web.UI.Controls.C1GridView.C1BoundField
                    HelpColums.DataField = arrcols(i)
                    HelpColums.HeaderText = arrcols(i)

                    HelpColums.SortDirection = C1SortDirection.Ascending
                    HelpColums.FilterOperator = FilterOperator.Contains
                    gdvHelp.Columns.Add(HelpColums)
                Next

            End If



            Dim IDColumn As New C1.Web.UI.Controls.C1GridView.C1BoundField
            IDColumn.DataField = "ReturnValues"
            IDColumn.HeaderText = ""
            IDColumn.Visible = False
            gdvHelp.Columns.Add(IDColumn)

            gdvHelp.DataBind()
        End Sub

        Protected Sub gdvHelp_PageIndexChanging(sender As Object, e As C1GridViewPageEventArgs)
            gdvHelp.PageIndex = e.NewPageIndex
            bind()
        End Sub

        Protected Sub Filter(sender As Object, e As C1.Web.UI.Controls.C1GridView.C1GridViewFilterEventArgs)
            flag = True
            '' bind()
        End Sub
        Protected Sub Sorting(sender As Object, e As C1.Web.UI.Controls.C1GridView.C1GridViewSortEventArgs)
            flag = True
            ''  bind()
        End Sub

        Protected Sub gdvHelp_DataBound(sender As Object, e As System.EventArgs)

            If (flag) Then

                gdvHelp.SelectedIndex = 0
                gdvHelp.PageIndex = 0
                bind()

            End If
        End Sub


        Protected Sub btnSearch_Click(sender As Object, e As System.EventArgs)

            Dim helpData As DataSet = DirectCast(ViewState("Data"), DataSet)

            Dim ShowColumn As String = ViewState("ShowColumn").ToString().Trim()
            Dim SearchCol As String = ViewState("SearchCol").ToString().Trim()

            Dim searchstr As String = ""
            Dim arrcols As String()
            If (SearchCol <> "") Then
                arrcols = SearchCol.Split(",")
            Else
                arrcols = ShowColumn.Split(",")
            End If

            For i As Integer = 0 To arrcols.Length - 1
                searchstr = searchstr & IIf(searchstr.Trim() = "", "", " OR ") & arrcols(i) & " like '%" & txtSearch.Text & "'"
            Next

            Dim dv As DataView
            If (txtSearch.Text <> "") Then

                dv = New DataView(helpData.Tables(0), searchstr, "", DataViewRowState.CurrentRows)

            Else

                dv = helpData.Tables(0).DefaultView
            End If
            gdvHelp.DataSource = dv
            gdvHelp.DataBind()

        End Sub


        Protected Sub gdvHelp_RowDataBound(sender As Object, e As C1GridViewRowEventArgs)



            If (e.Row.RowType = C1GridViewRowType.DataRow) Then

                If (Convert.ToInt16(ViewState("SelectionType")) = 6) Then

                    Dim chkSelect As HtmlInputCheckBox = New HtmlInputCheckBox()
                    chkSelect.ID = "chkHelp"
                    chkSelect.Name = "chkHelp"
                    chkSelect.Value = GetText(e.Row, DirectCast(ViewState("LinkOn"), String)) + "|" + GetText(e.Row, "ReturnValues")

                    e.Row.Cells(0).Controls.Add(chkSelect)

                    Dim text As String = GetText(e.Row, DirectCast(ViewState("LinkOn"), String))
                    Dim ID As String = GetText(e.Row, "ReturnValues")

                Else

                    Dim text As String = GetText(e.Row, DirectCast(ViewState("LinkOn"), String))
                    Dim ID As String = GetText(e.Row, "ReturnValues")
                    Dim hlnk As New HyperLink()
                    hlnk.Text = text
                    hlnk.NavigateUrl = "javascript:ShowDbClkCellVal('" + text.Replace("'", "''") + "','" + ID + "')"
                    hlnk.CssClass = "AncHomePage"
                    hlnk.Visible = True
                    e.Row.Cells(2).Controls.Add(hlnk)
                    ''e.Row.Cells(1).Style.Add("Border-Right", "solid 1px")

                    ''e.Row.Attributes.Add("ondblclick", "javascript:ShowDbClkCellVal('" + text.Replace("'", "''") + "','" + ID + "') this.style.font='Italic 12pt helvetica'this.style.color = 'Gray'")
                End If
            End If
        End Sub


        Public Function GetText(row As C1GridViewRow, fieldName As String) As String

            Dim grd As C1.Web.UI.Controls.C1GridView.C1GridView = DirectCast(row.NamingContainer, C1.Web.UI.Controls.C1GridView.C1GridView)
            Dim arrCols As String() = DirectCast(ViewState("ShowColumn"), String).Split(",")
            ''grd <> vbNull And
            If (Not grd Is Nothing And arrCols.Length < 2 And fieldName <> "ReturnValues") Then Return row.Cells(2).Text
            If (Not grd Is Nothing And arrCols.Length > 1 And fieldName <> "ReturnValues") Then

                For i As Integer = 0 To arrCols.Length - 1

                    If (arrCols(i) = fieldName) Then Return row.Cells(i + 2).Text
                Next
            End If
            ''grd <> DBNull.Value And 
            If (Not grd Is Nothing And fieldName = "ReturnValues") Then Return row.Cells(row.Cells.Count - 1).Text

            Return ""
        End Function

        Protected Sub btnPrint_Click(sender As Object, e As System.EventArgs)

            'this.c1PdfDocument1 = New C1.C1Pdf.C1PdfDocument()
            'gdvHelp.AllowPaging = False
            'btnSearch_Click(btnSearch, New EventArgs())
            'ExportC1.ReportHeaderText =ViewState("Caption")) // +"\n" + "ashish"
            'ExportC1.ReportHeaderTop = 10
            'ExportC1.ReportHeaderLeft = 40
            'ExportC1.ReportHeaderHeight = 30
            'ExportC1.ExportPdf(this.Page, this.gdvHelp, False)
            'gdvHelp.AllowPaging = True
            'btnSearch_Click(btnSearch, New EventArgs())
        End Sub

        Protected Sub btnExport_Click(sender As Object, e As System.EventArgs)

            'this.c1XLBook1 = New C1.C1Excel.C1XLBook()

            'gdvHelp.AllowPaging = False
            'btnSearch_Click(btnSearch, New EventArgs())
            'ExportC1.ReportHeaderText =ViewState("Caption")) // +"\n" + "ashish"
            'ExportC1.ReportHeaderTop = 10
            'ExportC1.ReportHeaderLeft = 40
            'ExportC1.ReportHeaderHeight = 30
            'ExportC1.ExportExcel(this.Page, this.gdvHelp)
            'gdvHelp.AllowPaging = True
            'btnSearch_Click(btnSearch, New EventArgs())




        End Sub

        Protected Sub btnAdd_Click(sender As Object, e As EventArgs)
        End Sub

        Protected Sub Page_Load(sender As Object, e As System.EventArgs) Handles Me.Load
            If Not Request("Helptext") Is Nothing Then ViewState("Helptext") = Request("Helptext") Else ViewState("Helptext") = ""
            If Not Request("ReturnValueBoxID") Is Nothing Then ViewState("hdHelpSelectID") = Request("ReturnValueBoxID") Else ViewState("hdHelpSelectID") = ""
            If Not Request("hdButton") Is Nothing Then ViewState("hdButton") = Request("hdButton").Trim() Else ViewState("hdButton") = ""
            If Not Request("SessionID") Is Nothing Then ViewState("SessionID") = Request("SessionID").Trim() Else ViewState("SessionID") = ""

            _AdditionalParameters = Session(ViewState("SessionID").ToString() & "AdditionalWhere")

            If (Not IsPostBack) Then

                bind()
            End If
        End Sub








        Protected Sub Page_PreInit(sender As Object, e As System.EventArgs) Handles Me.PreInit
            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)

        End Sub

        Protected Sub Page_PreLoad(sender As Object, e As System.EventArgs) Handles Me.PreLoad


        End Sub
    End Class
End Namespace