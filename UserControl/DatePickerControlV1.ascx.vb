Imports BuyerEaseBH
Namespace BuyerEaseBH
    <Themeable(True)> _
    Partial Public Class UserControl_DatePickerControlV1
        Inherits System.Web.UI.UserControl
        Private f As System.Web.UI.WebControls.UnitConverter = New UnitConverter()
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Private _hdObj As String

#Region " Formating "
        Public Enum ShowMode
            None = 0
            OnMouseOver = 1
            Always = 2
        End Enum

        Public Property border() As ShowMode
            Get
                If ViewState(Me.ID & "border") IsNot Nothing AndAlso ViewState(Me.ClientID & "border") Is Nothing Then
                    ViewState(Me.ClientID & "border") = CType(ViewState(Me.ID & "border"), ShowMode)
                End If
                If ViewState(Me.ClientID & "border") Is Nothing Then
                    Return ShowMode.None
                End If
                Return CType(ViewState(Me.ClientID & "border"), ShowMode)
            End Get
            Set(ByVal value As ShowMode)
                If value = border Then
                    Return
                End If
                ViewState(Me.ClientID & "border") = value
                tdDatePickerControl.Style.Remove("border")
                If value = ShowMode.Always Then
                    tdDatePickerControl.Style.Add("border", "1pt solid silver")
                Else
                    tdDatePickerControl.Style.Add("border", "0pt none transparent")
                End If
            End Set
        End Property
        Public Property icon() As ShowMode
            Get
                If ViewState(Me.ID & "icon") IsNot Nothing AndAlso ViewState(Me.ClientID & "icon") Is Nothing Then
                    ViewState(Me.ClientID & "icon") = CType(ViewState(Me.ID & "icon"), ShowMode)
                End If
                If ViewState(Me.ClientID & "icon") Is Nothing Then
                    Return ShowMode.None
                End If

                Return CType(ViewState(Me.ClientID & "icon"), ShowMode)
            End Get
            Set(ByVal value As ShowMode)
                If value = icon Then
                    Return
                End If
                ViewState(Me.ClientID & "icon") = value
                imgDatePickerControl.Style.Remove("visibility")
                imgDatePickerControl.Style.Add("visibility", (IIf((value = ShowMode.Always AndAlso Not [ReadOnly]), "", "hidden")))
            End Set
        End Property

        Public Property bgcolor() As String
            Get
                If ViewState(Me.ID & "bgcolor") IsNot Nothing AndAlso ViewState(Me.ClientID & "bgcolor") Is Nothing Then
                    ViewState(Me.ClientID & "bgcolor") = Trim(ViewState(Me.ID & "bgcolor"))
                End If
                Return Trim(ViewState(Me.ClientID & "bgcolor"))
            End Get
            Set(ByVal value As String)
                If value = bgcolor Then
                    Return
                End If
                ViewState(Me.ClientID & "bgcolor") = value
                txtDatePickerControl.Style.Remove("background-color")
                If Not String.IsNullOrEmpty(Trim(value)) Then
                    txtDatePickerControl.Style.Add("background-color", value)
                End If
            End Set
        End Property

        Public Property cssClass() As String
            Get
                If ViewState(Me.ID & "cssClass") IsNot Nothing AndAlso ViewState(Me.ClientID & "cssClass") Is Nothing Then
                    ViewState(Me.ClientID & "cssClass") = Trim(ViewState(Me.ID & "cssClass"))
                End If
                Return Trim(ViewState(Me.ClientID & "cssClass"))
            End Get
            Set(ByVal value As String)
                If value = cssClass Then
                    Return
                End If
                ViewState(Me.ClientID & "cssClass") = value
                Try
                    txtDatePickerControl.Attributes.Remove("class")
                Catch
                End Try
                If Not String.IsNullOrEmpty(Trim(value)) Then
                    txtDatePickerControl.Attributes.Add("class", value)
                End If
            End Set
        End Property

        Public Property Width() As Integer
            Get
                If ViewState(Me.ID & "Width") IsNot Nothing AndAlso ViewState(Me.ClientID & "Width") Is Nothing Then
                    ViewState(Me.ClientID & "Width") = Val(Trim((ViewState(Me.ID & "Width"))))
                End If
                Return Val(Trim((ViewState(Me.ClientID & "Width"))))
            End Get
            Set(ByVal value As Integer)
                If value = Width Then
                    Return
                End If
                ViewState(Me.ClientID & "Width") = value
                Try
                    tdDatePickerControl.Style.Remove("min-width")
                Catch
                End Try
                Try
                    tdDatePickerControl.Style.Remove("max-width")
                Catch
                End Try
                Try
                    divDatePickerControl.Style.Remove("max-width")
                Catch
                End Try
                Try
                    divDatePickerControl.Style.Remove("max-width")
                Catch
                End Try
                Try
                    txtDatePickerControl.Style.Remove("min-width")
                Catch
                End Try
                Try
                    txtDatePickerControl.Style.Remove("max-width")
                Catch
                End Try
                Try
                    txtDatePickerControl.Style.Remove("width")
                Catch
                End Try

                If value > 0 Then
                    tdDatePickerControl.Style.Add("min-width", value.ToString() & "px")
                    tdDatePickerControl.Style.Add("max-width", value.ToString() & "px")
                    divDatePickerControl.Style.Add("max-width", value.ToString() & "px")
                    divDatePickerControl.Style.Add("min-width", value.ToString() & "px")
                    txtDatePickerControl.Style.Add("min-width", (value - 15).ToString() & "px")
                    txtDatePickerControl.Style.Add("max-width", (value - 15).ToString() & "px")
                    txtDatePickerControl.Style.Add("width", (value - 15).ToString() & "px")
                End If
            End Set
        End Property

        Public Property cssStyle() As String
            Get
                If ViewState(Me.ID & "cssStyle") IsNot Nothing AndAlso ViewState(Me.ClientID & "cssStyle") Is Nothing Then
                    ViewState(Me.ClientID & "cssStyle") = Trim(ViewState(Me.ID & "cssStyle"))
                End If
                Return Trim(ViewState(Me.ClientID & "cssStyle"))
            End Get
            Set(ByVal value As String)
                If value = cssStyle Then
                    Return
                End If
                ViewState(Me.ClientID & "cssStyle") = value

                If String.IsNullOrEmpty(Trim(value)) Then
                    Return
                End If

                '#Region " Set Textbox Style "
                Dim iLoop As Integer
                Dim sRow As String(), sCol As String()
                sRow = cssStyle.Split(";"c)
                For iLoop = 0 To sRow.Length - 1
                    sCol = sRow(iLoop).Split(":"c)
                    If String.IsNullOrEmpty(Trim(sCol(0))) Then
                        Continue For
                    End If
                    Try
                        txtDatePickerControl.Style.Remove(sCol(0))
                        If sCol.Length > 1 AndAlso Not String.IsNullOrEmpty(Trim(sCol(1))) Then
                            txtDatePickerControl.Style.Add(sCol(0), sCol(1))
                        End If
                    Catch
                    End Try
                    '#End Region
                Next
            End Set
        End Property

#End Region

#Region " Properties "
         Public Property [ReadOnly]() As Boolean
            Get
                If ViewState(Me.ID & "ReadOnly") IsNot Nothing AndAlso ViewState(Me.ClientID & "ReadOnly") Is Nothing Then
                    ViewState(Me.ClientID & "ReadOnly") = Convert.ToBoolean(Trim(ViewState(Me.ID & "ReadOnly")))
                End If
                Return False ' Convert.ToBoolean(Trim(ViewState(Me.ClientID & "ReadOnly")))
            End Get
            Set(ByVal value As Boolean)
                If value = [ReadOnly] Then
                    Return
                End If
                ViewState(Me.ClientID & "ReadOnly") = value
                imgDatePickerControl.Style.Remove("visibility")
                imgDatePickerControl.Style.Add("visibility", (IIf((icon = ShowMode.Always AndAlso Not value), "", "hidden")))
                Try
                    txtDatePickerControl.Attributes.Remove("readonly")
                Catch
                End Try
                If value Then
                    txtDatePickerControl.Attributes.Add("readonly", "readonly")
                End If
            End Set
        End Property
        Public Property Mandatory() As Boolean
            Get
                If ViewState(Me.ID & "Mandatory") IsNot Nothing AndAlso ViewState(Me.ClientID & "Mandatory") Is Nothing Then
                    ViewState(Me.ClientID & "Mandatory") = True  'Convert.ToBoolean(Trim(ViewState(Me.ID & "Mandatory")))
                End If
                Return True 'Convert.ToBoolean(Trim(ViewState(Me.ClientID & "Mandatory")))
            End Get
            Set(ByVal value As Boolean)
                ViewState(Me.ClientID & "Mandatory") = value
            End Set
        End Property

        Public Property CallbackFunction() As String
            Get
                If ViewState(Me.ID & "CallbackFunction") IsNot Nothing AndAlso ViewState(Me.ClientID & "CallbackFunction") Is Nothing Then
                    ViewState(Me.ClientID & "CallbackFunction") = Convert.ToBoolean(Trim(ViewState(Me.ID & "CallbackFunction")))
                End If
                Return True ' Convert.ToBoolean(Trim(ViewState(Me.ClientID & "CallbackFunction")))
            End Get
            Set(ByVal value As String)
                ViewState(Me.ClientID & "CallbackFunction") = value
            End Set
        End Property

        Public Property [Date]() As String
            Get
                Return txtDatePickerControl.Value
            End Get
            Set(ByVal value As String)
                If value = [Date] Then
                    Return
                End If
                txtDatePickerControl.Value = value
            End Set
        End Property
        Public Property DateFormat() As String
            Get
                ' Converts.ToString(ViewState[this.ClientID + "DateFormat"]); 
                Return ViewState(Me.ClientID & "DateFormat")
            End Get
            Set(ByVal value As String)
                ViewState(Me.ClientID & "DateFormat") = value
            End Set
        End Property
        Public Property [HiddenField]() As String
            Get
                Return _hdObj
            End Get
            Set(ByVal value As String)
                _hdObj = value
            End Set
        End Property

#End Region

        Public Sub SetAtForm(ByVal iWidth As Integer, ByVal bMandatory As Boolean)
            border = ShowMode.Always
            icon = ShowMode.OnMouseOver
            Width = iWidth
            Mandatory = bMandatory
        End Sub
#Region " Page Methods "
        Protected Sub Page_PreInit(ByVal sender As Object, ByVal e As EventArgs)
        End Sub
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles MyBase.Load
            Dim sVal As String

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            '#Region " Attach Events "
            sVal = "ShowC1DatePickerObject(" & Chr(34) & tdDatePickerControl.ClientID & Chr(34) & ", " _
                & Chr(34) & border.ToString() & Chr(34) & ", " & Chr(34) & icon.ToString() & Chr(34) & ", " _
                & IIf([ReadOnly], "false", "true") & ", " & _
                Chr(34) & imgDatePickerControl.ClientID & Chr(34)
            tdDatePickerControl.Attributes.Add("onmouseover", sVal & ",true)")
            tdDatePickerControl.Attributes.Add("onmouseout", sVal & ",false)")
            txtDatePickerControl.Attributes.Add("onblur", "Validating_DateField(" & txtDatePickerControl.ClientID & "," & _hdObj & ",0)")
            txtDatePickerControl.Attributes.Add("onchange", "Validating_DateField(" & txtDatePickerControl.ClientID & "," & _hdObj & ",0)")
            'txtDatePickerControl.Attributes.Add("onchange", Me.ClientID & "_Date_Validating(this)")

            imgDatePickerControl.Src = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) + "/Images/CalendarIcon.gif"
            imgDatePickerControl.Attributes.Add("onclick", "ShowC1Calendar(" & Chr(34) & Me.ClientID & Chr(34) & ", " & Chr(34) & txtDatePickerControl.ClientID & Chr(34) & ")")
            '#End Region

            txtDatePickerControl.Value = [Date]

            BuildClientSideScript()


        End Sub
#End Region

#Region " Build Client-side Script "
        Private Sub BuildClientSideScript()

            ' ---- Include Script Files --------------------------------------------
            ' ----------------------------------------------------------------------

            Dim sbScript As New System.Text.StringBuilder("")

            sbScript.Append("<script language='javascript' type='text/javascript'>" & vbNewLine)

            '#Region " Declare Variables "
            ' ---- Declare Variables -----------------------------------------------
            sbScript.Append("   var " & Me.ClientID & "_Date = '" & (IIf(Not String.IsNullOrEmpty(Trim([Date])), [Date], (IIf(Mandatory, DateTime.Now.ToString(DateFormat), "")))) & "';" & vbNewLine)
            ' ----------------------------------------------------------------------
            '#End Region

            '#Region " Get & Set Value "
            ' ---- Get Value ------------------------------------------------------
            sbScript.Append("function " & Me.ClientID & "_GetValue() {" & vbNewLine)
            sbScript.Append("   return " & Me.ClientID & "_Date;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            ' ---- Set Value ------------------------------------------------------
            sbScript.Append("function " & Me.ClientID & "_SetValue(value) {" & vbNewLine)
            sbScript.Append(" var oText; " & vbNewLine)
            sbScript.Append(" oText = document.getElementById('" + txtDatePickerControl.ClientID & "');" & vbNewLine)
            sbScript.Append(" if(oText == null) return;" & vbNewLine)
            sbScript.Append(" oText.value = value;" & vbNewLine)
            sbScript.Append(" " & Me.ClientID & "_Date = value;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            '#End Region

            '#Region " Date Selected "
            ' ---- Date Fed --------------------------------------------------------
            sbScript.Append("function " & Me.ClientID & "_Date_Validating(oText) {" & vbNewLine)
            If [ReadOnly] Then
                sbScript.Append(" return true;" & vbNewLine)
            End If
            sbScript.Append("   if(oText == null) return true;" & vbNewLine)
            sbScript.Append("   var bRollback = false;" & vbNewLine)
            sbScript.Append("   if(!IsBlank(oText.value)) {" & vbNewLine)
            sbScript.Append("       oText.value = getDate(oText.value);" & vbNewLine)
            sbScript.Append("       bRollback = IsBlank(oText.value);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            If Mandatory Then
                sbScript.Append("   else bRollback = true;" & vbNewLine)
            End If

            sbScript.Append("   if(bRollback) { " & vbNewLine)
            sbScript.Append("       oText.value = " & Me.ClientID & "_Date;" & vbNewLine)
            sbScript.Append("       oText.focus();" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   " & Me.ClientID & "_Date_AfterEdit();" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Date Selected ---------------------------------------------------
            sbScript.Append("function " & Me.ClientID & "_Date_AfterEdit() {" & vbNewLine)
            If [ReadOnly] Then
                sbScript.Append(" return true;" & vbNewLine)
            End If
            sbScript.Append("   var oText;" & vbNewLine)
            sbScript.Append("   oText = document.getElementById('" + txtDatePickerControl.ClientID & "');" & vbNewLine)
            sbScript.Append("   if(oText == null) return false;" & vbNewLine)
            If Mandatory Then
                sbScript.Append("   if(oText.value == '') {" & vbNewLine)
                sbScript.Append("       oText.value = " & Me.ClientID & "_Date;" & vbNewLine)
                sbScript.Append("       oText.focus();" & vbNewLine)
                sbScript.Append("       return false;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            End If

            sbScript.Append(" var bChanged = oText.value.toLowerCase() != " & Me.ClientID & "_Date.toLowerCase();" & vbNewLine)
            sbScript.Append("   " & Me.ClientID & "_Date = oText.value;" & vbNewLine)

            If Not String.IsNullOrEmpty(Trim(CallbackFunction)) Then
                sbScript.Append("   if(bChanged) " & CallbackFunction.Replace("##DATVALUE##", Me.ClientID & "_Date") & ";" & vbNewLine)
            End If

            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            '#End Region



            sbScript.Append("</script>" & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace