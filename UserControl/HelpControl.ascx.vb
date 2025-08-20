Imports System.Web.Services
Imports System.Web.Script.Services
Imports System.Collections.Generic

Namespace BuyerEaseBH
    Partial Class UserControl_HelpControl
        Inherits System.Web.UI.UserControl
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet
        Dim uCnvtr As New UnitConverter()
        Public _UserPreference As Integer

        Private _VisualStylePath As String
        Public Property VisualStylePath() As String
            Get
                Return _VisualStylePath
            End Get
            Set(ByVal value As String)
                _VisualStylePath = value
            End Set
        End Property
        Private _VisualStyle As String
        Public Property VisualStyle() As String
            Get
                Return _VisualStyle
            End Get
            Set(ByVal value As String)
                _VisualStyle = value
            End Set
        End Property

        Private _SelectID As String
        Public Property SelectID() As String
            Get
                Return hdHelpSelectID.Value
            End Get
            Set(ByVal value As String)
                _SelectID = value
                hdHelpSelectID.Value = value
            End Set
        End Property
        Private _HelpText As String
        Public Property HelpText() As String
            Get
                Return txtHelp.Text
            End Get
            Set(ByVal value As String)
                txtHelp.Text = value
            End Set
        End Property

        Private _HelpId As String
        Public Property HelpId() As String
            Get
                Return _HelpId
            End Get
            Set(ByVal value As String)
                _HelpId = value
            End Set
        End Property

        Private _AdditionalParameters As Dictionary(Of String, ArrayList)
        Public Property AdditionalParameters() As Dictionary(Of String, ArrayList)
            Get
                Return _AdditionalParameters
            End Get
            Set(ByVal value As Dictionary(Of String, ArrayList))
                _AdditionalParameters = value
                If (Not value Is Nothing) Then
                    Session(Me.ClientID & "AdditionalWhere") = AdditionalParameters
                End If
            End Set
        End Property
        Private _OnChangeFxn As String
        Public Property OnChangeFxn() As String
            Get
                Return _OnChangeFxn
            End Get
            Set(ByVal value As String)
                _OnChangeFxn = value
            End Set
        End Property
        Private _DefaultText As String
        Public Property DefaultText() As String
            Get
                Return _DefaultText
            End Get
            Set(ByVal value As String)
                _DefaultText = value
            End Set
        End Property

        Private _Width As String
        Public Property Width() As String
            Get
                Return _Width
            End Get
            Set(ByVal value As String)
                _Width = value
                Dim wth As Integer
                wth = Val(value.Replace("px", ""))
                txtHelp.Width = uCnvtr.ConvertFromString((wth - 40).ToString())
                ddlHelp.Width = uCnvtr.ConvertFromString((wth - 40).ToString())

            End Set
        End Property

        Protected Sub Page_Load(sender As Object, e As System.EventArgs) Handles Me.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            ViewState("SelectID") = hdHelpSelectID.Value
            ViewState("HelpText") = txtHelp.Text
            Dim ds As New DataSet
            ds = CommonFxn.GetData("Select * from sysHelpSubSystem where HelpId='" & HelpId & "'")
           
            _UserPreference = ds.Tables(0).Rows(0)("UserPreference")
            '_UserPreference = 1

            ddlHelp.Visible = IIf(_UserPreference = 1, True, False)
            txtHelp.Visible = IIf(_UserPreference <> 1, True, False)
            If (_UserPreference = 1) Then
                Dim ds1 As New DataSet
                ds1 = CommonFxn.GetData(ds.Tables(0).Rows(0)("Query"))
                ddlHelp.DataSource = ds1.Tables(0)
                Dim strArr() As String
                strArr = ds.Tables(0).Rows(0)("ShowColumn").ToString().Split(",")
                    If (IsPostBack <> True) Then
                        ddlHelp.DataTextField = strArr(0)
                        ddlHelp.DataValueField = "ReturnValues"
                        'ddlHelp.Width = 30
                        ddlHelp.DataBind()
                    End If

            End If

        End Sub

        Protected Sub ddlHelp_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles ddlHelp.SelectedIndexChanged
            ViewState("SelectID") = ddlHelp.SelectedValue
            ViewState("HelpText") = ddlHelp.Text
        End Sub
    End Class

End Namespace
