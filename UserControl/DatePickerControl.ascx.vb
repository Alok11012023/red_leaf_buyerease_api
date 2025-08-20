Imports System.Web.Services
Imports System.Web.Script.Services
Imports System.Collections.Generic
Namespace BuyerEaseBH
    Partial Class UserControl_DatePickerControl
        Inherits System.Web.UI.UserControl
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Private _dtValue As String = DateTime.Now.ToString("dd/MMM/yyyy")
        Private _dtformat As String = "dd/MMM/yyyy"

        Dim f As New System.Web.UI.WebControls.UnitConverter()
        Public Property DateFormat() As String
            Get
                Dim dtP As C1.Web.UI.Controls.C1Input.C1DateInput
                dtP = DirectCast(tdContent.FindControl(Me.ID + "_" + "dtPicker"), C1.Web.UI.Controls.C1Input.C1DateInput)
                If (Not dtP Is Nothing) Then

                    Return dtP.DateFormat
                End If
                Return _dtformat
            End Get
            Set(ByVal value As String)

                _dtformat = value
                Dim dtP As C1.Web.UI.Controls.C1Input.C1DateInput
                dtP = DirectCast(tdContent.FindControl(Me.ID + "_" + "dtPicker"), C1.Web.UI.Controls.C1Input.C1DateInput)
                If (Not dtP Is Nothing) Then
                    dtP.DateFormat = value
                End If

            End Set
        End Property
        Public Property DateValue() As String
            Get
                Dim dtP As C1.Web.UI.Controls.C1Input.C1DateInput

                dtP = DirectCast(tdContent.FindControl(Me.ID + "_" + "dtPicker"), C1.Web.UI.Controls.C1Input.C1DateInput)
                If (Not dtP Is Nothing) Then

                    Return dtP.Date.ToString(DateFormat)
                End If
                Return _dtValue
            End Get
            Set(ByVal value As String)

                Dim dtP As C1.Web.UI.Controls.C1Input.C1DateInput

                dtP = DirectCast(tdContent.FindControl(Me.ID + "_" + "dtPicker"), C1.Web.UI.Controls.C1Input.C1DateInput)
                _dtValue = value
                If (Not dtP Is Nothing) Then

                    dtP.Date = Convert.ToDateTime(_dtValue)
                End If

            End Set
        End Property
        Public ds As DataSet
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)

            If (tdcheckBox.Controls.Count < 2) Then

                Dim chk As New CheckBox()
                chk.ID = Me.ID + "_" + "chkMakeNull"
                chk.AutoPostBack = True
                AddHandler chk.CheckedChanged, AddressOf Me.chkMakeNull_CheckedChanged
                ''chk.CheckedChanged +=new EventHandler(chkMakeNull_Changed)
                tdcheckBox.Controls.Add(chk)
            End If

            If (tdContent.Controls.Count < 3) Then

                Dim dtCalender As New C1.Web.UI.Controls.C1Calendar.C1Calendar()
                dtCalender.ID = Me.ID + "_" + "dtCalender"
                dtCalender.Height = f.ConvertFromString("160px")
                dtCalender.Width = f.ConvertFromString("200px")
                dtCalender.PopupMode = True
                If (DateValue <> "") Then
                    dtCalender.SelectedDate = Convert.ToDateTime(DateValue)
                Else
                    dtCalender.SelectedDate = Convert.ToDateTime(DateTime.Now.ToString("dd/MMM/yyyy"))
                End If

                dtCalender.Attributes.Add("runat", "server")
                tdContent.Controls.Add(dtCalender)

                Dim dtPicker As New C1.Web.UI.Controls.C1Input.C1DateInput()
                dtPicker.ID = Me.ID + "_" + "dtPicker"
                dtPicker.CustomButtonAlign = C1.Web.UI.Controls.C1Input.ButtonsDisplayPosition.Right
                dtPicker.ShowNullText = True
                dtPicker.NullText = "Null"
                If (DateValue <> "") Then
                    dtPicker.Date = Convert.ToDateTime(DateValue)
                Else
                    dtPicker.Date = Convert.ToDateTime(DateTime.Now.ToString("dd/MMM/yyyy"))
                End If
                dtPicker.WebCalendar = dtCalender.ID
                dtPicker.Width = f.ConvertFromString("155px")
                dtPicker.CssClass = "style1"
                dtPicker.Style.Add("left", "0px")
                dtPicker.Style.Add("top", "0px")
                dtPicker.Style.Add("height", "22px")
                dtPicker.Attributes.Add("runat", "server")

                dtPicker.DateFormat = IIf((DateFormat = ""), "dd/MMM/yyyy", DateFormat)
                tdContent.Controls.Add(dtPicker)

            End If

            If (Not IsPostBack) Then

                Dim dtP As C1.Web.UI.Controls.C1Input.C1DateInput
                dtP = DirectCast(tdContent.FindControl(Me.ID + "_" + "dtPicker"), C1.Web.UI.Controls.C1Input.C1DateInput)
                Dim chk1 As CheckBox
                chk1 = DirectCast(tdcheckBox.FindControl(Me.ID + "_" + "chkMakeNull"), CheckBox)

                If (Not dtP Is Nothing And Not chk1 Is Nothing) Then

                    chk1.Checked = (Not dtP.Text Is Nothing)
                    dtP.Enabled = chk1.Checked
                End If
            End If

        End Sub
        Protected Sub chkMakeNull_CheckedChanged(ByVal sender As Object, ByVal e As System.EventArgs)
            Dim dtP As C1.Web.UI.Controls.C1Input.C1DateInput
            dtP = DirectCast(tdContent.FindControl(Me.ID + "_" + "dtPicker"), C1.Web.UI.Controls.C1Input.C1DateInput)
            If (Not dtP Is Nothing) Then

                Dim chk As CheckBox
                chk = DirectCast(sender, CheckBox)
                dtP.Text = IIf((chk.Checked), dtP.Text, "Null")
                dtP.Enabled = chk.Checked
            End If
        End Sub
    End Class
End Namespace

  
     

        


    