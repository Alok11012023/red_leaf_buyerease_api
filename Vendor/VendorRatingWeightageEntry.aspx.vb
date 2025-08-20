Imports Microsoft.VisualBasic
Imports System.Data
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports System.DataType
Imports System.IO
Namespace BuyerEaseBH

    Partial Class VendorRatingWeightageEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet, ds As New DataSet()
        Public dtFormConfig, dtParameters, dtRating As DataTable
        Public intMode, intAction, intDtFormat, IsColor, IsWidth, iStatus, iVendorCount, iParameterCount As Integer
        Public strFrmState, strpRowID, strOptionID, strCatgID, strItemType, strAuditLog, strAnchorStringDtl, strItemID, strReqID1, strValue As String
        Public blnEditItem, blnApprove, isDownload As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow

        Private openXMLCommon As OpenXMLCommon
        Private xlsDoc As SpreadsheetDocument
        Dim rowIndex, colIndex, styleIndex, intColCount, intDNAmtColumn, iSr As Integer
        Dim sw As StreamWriter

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

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(VendorRatingWeightageEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Response.Redirect(CommonFxn.GLogin)
            End If

            intMode = Val(Request("intMode"))

            strpRowID = Trim(Request("pRowID"))
            strItemID = Trim(Request("hdItemID"))
            strReqID1 = Trim(Request("hdReqID1"))
            If Not String.IsNullOrEmpty(strItemID) Then
                strItemID = strItemID.Split("|")(0)
            End If

            If Not IsNothing(Request("hdpRowID")) Then strpRowID = Trim(Request("hdpRowID"))
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("dateformat") = 2, 2, 1)

            If Not FillDetail() Then Response.Redirect(CommonFxn.GErrorPage)

            btnUpdate.Attributes.Add("onclick", "return callsubmit()")

            Me.Title = "Vendor Rating Weightage Allocation"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region " Load Data "
        Private Function FillDetail() As Boolean
            Dim strQry As String
            Dim Drow As DataRow

            '---- Check User Rights ----------------------------------------
            blnEditItem = False
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001", strItemType) Then
                    Response.Redirect(CommonFxn.GErrorPage)
                End If
                blnEditItem = True
            Else
                blnEditItem = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011", strItemType)
                intMode = IIf(blnEditItem, 2, 0)
            End If
            '---------------------------------------------------------------

            ' ======== Load Data ===================================================================
            strQry = "Select gdParam.pGenRowID As pRowID, gdParam.MainDescr, gdParam.numVal1 As Weightage, gdParam.numVal2 As Seq, gdParam.numVal3 As Marks " & _
                " From GenMst gdParam " & _
                " Where gdParam.GenID = '605'" & _
                " Order by gdParam.numVal2 "

            strQry &= "Select c.pRowID, c.ParameterID, c.GreaterThanValue, c.LessThanValue, c.Rating " & _
                " From VendorRatingConfig c "

            '---------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtParameters = DataSet.Tables(0)
            dtRating = DataSet.Tables(1)
            iParameterCount = dtParameters.Rows.Count
            ' ======================================================================================

            '------- Set Visibility ----------------------------------------
            btnUpdate.Visible = intMode > 0 And iParameterCount > 0
            '---------------------------------------------------------------
           
            Return True
        End Function

#End Region

#Region " Display Data "
        Public Sub DisplayParameters()

            Write("<table id='tblParam' width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")

            ' ----- Heading -------------------
            Write("<tr class='silver' height='30'>")
            Write("<td align='center' class='BorderTopSilver BorderBottomSilver BorderLeftSilver questext2'><b>S.No</b></td>")
            Write("<td class='BorderTopSilver BorderBottomSilver BorderLeftSilver questext2'><b>Parameters</b></td>")
            Write("<td align='center' class='BorderTopSilver BorderBottomSilver BorderLeftSilver questext2'><b>Weightage</b></td>")
            Write("<td align='center' class='BorderTopSilver BorderBottomSilver BorderLeftSilver questext2'><b>Max. Marks</b></td>")
            Write("<td align='center' class='BorderTopSilver BorderBottomSilver BorderLeftSilver questext2'><b>Sequence</b></td>")
            Write("<td align='center' class='BorderTopSilver BorderBottomSilver BorderLeftSilver BorderRightSilver questext2'><b>Rating Configuration</b></td>")
            Write("</tr>")
            ' ---------------------------------


            ' ----- Data ----------------------
            For i = 0 To dtParameters.Rows.Count - 1
                Write("<tr height='24'>")
                Write("<td align='center' class='BorderBottom BorderLeftSilver questext2'>" & (i + 1) & "</td>")
                'Response.Write("<td class='BorderBottom BorderLeft questext2'><a class='questions' href=javascript:jsCallMasterForm('605')>" & dtParameters.Rows(i)("MainDescr") & "</a></td>")
                Write("<td class='BorderBottom BorderLeft questext2'>" & dtParameters.Rows(i)("MainDescr") & "</td>")

                ' Weightage
                Write("<td align='center' class='BorderBottom BorderLeft questext2'>")
                Write("<input type='text' class='InputNoBorder questext2' onblur='javascript:checkNumeric(this)' style='width:70px;text-align:right' id='txtWeight_" & i.ToString() & "' value=" & Val(dtParameters.Rows(i)("Weightage")) & " />")
                Write("<input type='hidden' id='hdID_" & i.ToString() & "' value='" & Trim(dtParameters.Rows(i)("pRowID")) & "'>")
                Write("</td>")

                ' Max Marks
                Write("<td align='center' class='BorderBottom BorderLeft questext2'>")
                Write("<input type='text' class='InputNoBorder questext2' " & IIf(dtParameters.Rows(i)("pRowID").ToString().Substring(0, 3) = "SYS", "readonly", "") & " onblur='javascript:checkNumeric(this)' style='width:70px;text-align:right' id='txtMarks_" & i.ToString() & "' value=" & Val(dtParameters.Rows(i)("Marks")) & " />")
                Write("</td>")

                ' Sequence
                Write("<td align='center' class='BorderBottom BorderLeft questext2'>")
                Write("<input type='text' class='InputNoBorder questext2' onblur='javascript:checkNumeric(this)' style='width:70px;text-align:right' id='txtSeq_" & i.ToString() & "' value=" & Val(dtParameters.Rows(i)("Seq")) & " />")
                Write("</td>")


                ' Rating Configuration
                Write("<td align='center' class='BorderBottom BorderRightSilver BorderLeft questext2'>")
                DisplayRatingConfig(Trim(dtParameters.Rows(i)("pRowID")))
                Write("</td>")

                Write("</tr>")
            Next

            ' ---------------------------------

            Write("</table>")
            Write("<br/><br/>")
        End Sub

        Private Sub Write(ByVal value As String)
            Response.Write(value)
        End Sub

        Private Sub DisplayRatingConfig(ByVal ParameterID As String)
            Dim dr() As DataRow
            Dim gt, lt As Double
            Dim pRowID As String

            Write("<table cellspacing=0>")

            ' Heading
            Write("<tr class='silver'>")
            Write("<td align='center' class='BorderBottom BorderTopSilver BorderLeftSilver questext2'>>= (Marks)</td>")
            Write("<td align='center' class='BorderBottom BorderTopSilver BorderLeftSilver questext2'><= (Marks)</td>")
            Write("<td align='center' class='BorderBottom BorderTopSilver BorderLeftSilver BorderRightSilver questext2'>Rating</td>")
            Write("</tr>")

            For i = 5 To 1 Step -1

                dr = dtRating.Select("ParameterID = '" & ParameterID & "' And Rating = " & i)
                gt = 0 : lt = 0 : pRowID = ""
                If dr.Length > 0 Then
                    gt = Val(dr(0)("GreaterThanValue"))
                    lt = Val(dr(0)("LessThanValue"))
                    pRowID = Trim(dr(0)("pRowID").ToString())
                End If

                Write("<tr>")
                Write("<td align='center' class='BorderBottom BorderLeft questext2'>")
                Write("<input type='hidden' id='hdRateConfigID_" & ParameterID & "_" & i.ToString() & "' value='" & pRowID & "'>")
                Write("<input type='text' class='InputNoBorder questext2' onblur='javascript:checkNumeric(this)' style='width:50px;text-align:right' id='txtGT_" & ParameterID & "_" & i.ToString() & "' value=" & gt & " />")
                Write("</td>")

                Write("<td align='center' class='BorderBottom BorderLeft questext2'>")
                Write("<input type='text' class='InputNoBorder questext2' onblur='javascript:checkNumeric(this)' style='width:50px;text-align:right' id='txtLT_" & ParameterID & "_" & i.ToString() & "' value=" & lt & " />")
                Write("</td>")

                Write("<td align='center' class='BorderBottom BorderLeft BorderRight questext2'>" & i.ToString() & "</td>")

                Write("</tr>")
            Next

            Write("</table>")
        End Sub

#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry As String
            Dim blnItemDirty, blnItemListDirty As Boolean

            ' -- Get The Values From Datatable -----------------------------------
            strQry = "" : blnItemDirty = Trim(strpRowID) = ""
           
            ' --------------------------------------------------------------------

            blnItemListDirty = GetParametersList()

            ' ------------------------------------------------------------------------------------------
            ' --- Save Records ---------------------------------------------------
            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then ErrorCode2Msg("Unable To Connect To The Database") : Exit Sub

            ' --------------------------------------------------------------------


            ' --- Save Item List--------------------------------------------------
            If blnItemListDirty Then
                If Not SaveParameterList() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If

                If Not SaveRating() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If

            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ' ===========================================================================================================

            FillDetail()
            intAction = 1
            ErrorCode2Msg("")
        End Sub

        Private Sub ErrorCode2Msg(ByVal int0ErrMsg As String)
            lblErrorMsg.Visible = IIf(Trim(int0ErrMsg) = "", False, True)
            lblErrorMsg.Text = Trim(int0ErrMsg)
        End Sub

        Private Function SaveParameterList() As Boolean
            Dim i As Integer
            Dim strQry As String

            For i = 0 To dtParameters.Rows.Count - 1
                strQry = "Update GenMst Set " & _
                    " numVal1 = " & Val(dtParameters.Rows(i).Item("Weightage")) & ", " & _
                    " numVal2 = " & Val(dtParameters.Rows(i).Item("Seq")) & ", " & _
                    " numVal3 = " & Val(dtParameters.Rows(i).Item("Marks")) & ", " & _
                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pGenRowID = '" & Trim(dtParameters.Rows(i).Item("pRowID")) & "' "

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not update Item List ")
                    Return False
                End If
            Next
            Return True
        End Function

        Private Function SaveRating() As Boolean
            Dim strQry, sNewID As String

            For j = 0 To dtRating.Rows.Count - 1
                If Trim(dtRating.Rows(j).Item("pRowID")) = "" Then

                    sNewID = CommonFxn.GenerateNewID("VendorRatingConfig")

                    strQry = "Insert into VendorRatingConfig (pRowID, LocID, ParameterID, GreaterThanValue, LessThanValue, Rating, recUser, recAddUser) " & _
                        " Values( " & _
                        " '" & sNewID & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                        " '" & Trim(dtRating.Rows(j)("ParameterID")) & "'," & _
                        " " & Val(dtRating.Rows(j)("GreaterThanValue")) & "," & _
                        " " & Val(dtRating.Rows(j)("LessThanValue")) & "," & _
                        " " & Val(dtRating.Rows(j)("Rating")) & "," & _
                        " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "' " & _
                        " )"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Rating Config")
                        Return False
                    End If
                Else
                    strQry = "Update VendorRatingConfig Set " & _
                        " GreaterThanValue = " & Val(dtRating.Rows(j).Item("GreaterThanValue")) & ", " & _
                        " LessThanValue = " & Val(dtRating.Rows(j).Item("LessThanValue")) & ", " & _
                        " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & Trim(dtRating.Rows(j).Item("pRowID")) & "' "

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not update Rating Config ")
                        Return False
                    End If
                End If
            Next
            Return True
        End Function


        Private Function GetParametersList() As Boolean
            Dim i As Integer
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr() As DataRow
            Dim blnDirty As Boolean

            strTemp = Trim(Request("hdWeightage_Save"))
            If Trim(strTemp) = "" Then Return False

            arrTemp = Split(strTemp, "|~!")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "!~|")
                dr = dtParameters.Select("pRowID = '" & Trim(arrVal(0)) & "' And pRowID <> ''")
                If dr.Length < 1 Then
                Else
                    dr(0).Item("Weightage") = Val(arrVal(1))
                    dr(0).Item("Marks") = Val(arrVal(2))
                    dr(0).Item("Seq") = Val(arrVal(3))
                    blnDirty = True
                End If

                GetRatingList(Trim(arrVal(4)))
            Next
            Return blnDirty
        End Function

        Private Function GetRatingList(ByVal RatingList As String) As Boolean
            Dim i As Integer
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean

            strTemp = RatingList
            If Trim(strTemp) = "" Then Return False

            arrTemp = Split(strTemp, "^")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "_")
                dr = dtRating.Select("pRowID = '" & Trim(arrVal(1)) & "' And pRowID <> ''")
                If dr.Length < 1 Then
                    Ndr = dtRating.NewRow()
                    Ndr("ParameterID") = arrVal(0)
                    Ndr("pRowID") = arrVal(1)
                    Ndr("GreaterThanValue") = arrVal(2)
                    Ndr("LessThanValue") = arrVal(3)
                    Ndr("Rating") = arrVal(4)
                    dtRating.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("GreaterThanValue") = Val(arrVal(2))
                    dr(0).Item("LessThanValue") = Val(arrVal(3))
                    dr(0).Item("Rating") = Val(arrVal(4))
                    blnDirty = True
                End If

            Next
            Return blnDirty
        End Function

#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.VendorRatingWeightageEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('VENDORRATINGWEIGHTAGEENTRY', VendorRatingWeightageEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Call Submit -----------------------------------------------------
            sbScript.Append(" function callsubmit() { " & vbNewLine)
            sbScript.Append("   var str='', i; " & vbNewLine)

            sbScript.Append("   if(!ParamList_Save()) return false; " & vbNewLine)
            sbScript.Append("   return true; " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intAction = 1 Then
                sbScript.Append("   if (GetParentObjectByID('btnPageGo') != null) " & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('btnPageGo', '', 'click', '');" & vbNewLine)
                sbScript.Append("   else SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight-20, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace